import React, { useEffect, useState } from "react";
import { createRoot } from "react-dom/client";
import App from "./App.jsx";
import VendedorApp from "./vendedor.jsx";
import { supabase, configurado, instalarAlmacen, hayDatos, obtenerPerfil, restaurarRespaldo, copiaDelServidor, restaurarDesdeArchivo } from "./storage.js";

const caja = { maxWidth: 380, margin: "10vh auto", background: "#fff", border: "1px solid #D8DEE2", borderRadius: 10, padding: 28, boxShadow: "0 2px 14px rgba(0,0,0,.06)" };
const inp = { width: "100%", boxSizing: "border-box", padding: "10px 12px", border: "1px solid #D8DEE2", borderRadius: 6, fontSize: 15, marginBottom: 12 };
const btn = { width: "100%", padding: "11px 14px", background: "#2563EB", color: "#FFFFFF", border: "none", borderRadius: 6, fontSize: 15, fontWeight: 600, cursor: "pointer" };

function Login() {
  const [email, setEmail] = useState(""); const [pass, setPass] = useState(""); const [err, setErr] = useState(""); const [cargando, setCargando] = useState(false);
  async function entrar(e) {
    e.preventDefault(); setErr(""); setCargando(true);
    const { error } = await supabase.auth.signInWithPassword({ email: email.trim(), password: pass });
    setCargando(false);
    if (error) {
      const t = String(error.message || "");
      setErr(/invalid login credentials/i.test(t) ? "Correo o contraseña incorrectos (si estás seguro de que son correctos, revisa que el usuario esté confirmado en Supabase)"
        : /email not confirmed/i.test(t) ? "El usuario no está confirmado. En Supabase: Authentication > Users > ⋯ > Confirm user"
        : /failed to fetch|network|load failed/i.test(t) ? "No se pudo conectar con Supabase. Revisa VITE_SUPABASE_URL en Vercel y que el proyecto no esté pausado"
        : /invalid api key|apikey/i.test(t) ? "La clave VITE_SUPABASE_ANON_KEY de Vercel es incorrecta"
        : "Error: " + t);
    }
  }
  return (
    <form style={caja} onSubmit={entrar}>
      <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 4 }}><svg viewBox="0 0 48 48" width="40" height="40"><defs><linearGradient id="sg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stopColor="#3B82F6" /><stop offset="1" stopColor="#1D4ED8" /></linearGradient></defs><rect width="48" height="48" rx="11" fill="url(#sg)" /><path d="M32.5 15.5C28.5 11.8 17.5 12.2 17.5 19.8c0 8 13.5 5.2 13.5 13.2 0 7.2-10.8 7.6-15.5 2.7" fill="none" stroke="#fff" strokeWidth="4.6" strokeLinecap="round" /><circle cx="35.5" cy="11.5" r="3.3" fill="#7DD3FC" /></svg><h2 style={{ margin: 0, color: "#182228" }}>Salue</h2></div>
      <p style={{ margin: "0 0 18px", color: "#5F717C", fontSize: 14 }}>Gestión para distribuidoras · inicia sesión para continuar</p>
      <input style={inp} type="email" placeholder="Correo" autoComplete="username" value={email} onChange={(e) => setEmail(e.target.value)} required />
      <input style={inp} type="password" placeholder="Contraseña" autoComplete="current-password" value={pass} onChange={(e) => setPass(e.target.value)} required />
      {err && <div style={{ color: "#C0432F", fontSize: 13.5, marginBottom: 10 }}>{err}</div>}
      <button style={btn} disabled={cargando}>{cargando ? "Entrando…" : "Entrar"}</button>
    </form>
  );
}

function Primera({ listo }) {
  const [msg, setMsg] = useState(""); const [busy, setBusy] = useState(false);
  async function cargar(file) {
    if (!file) return; setBusy(true); setMsg("");
    try { const n = await restaurarRespaldo(JSON.parse(await file.text())); setMsg(`Listo: se cargaron ${n} grupos de datos.`); setTimeout(listo, 800); }
    catch (e) { setMsg(e.message || "No se pudo leer el archivo"); setBusy(false); }
  }
  async function empezarEnBlanco() {
    setBusy(true); setMsg("");
    try { await window.storage.set("srtf-productos", "[]"); listo(); } // deja una marca para que no vuelva a pedir la bienvenida
    catch (e) { setMsg("No se pudo guardar: " + (e.message || e)); setBusy(false); }
  }
  return (
    <div style={{ ...caja, maxWidth: 480 }}>
      <h2 style={{ margin: "0 0 8px", color: "#182228" }}>Bienvenido a Salue</h2>
      <p style={{ color: "#5F717C", fontSize: 14, lineHeight: 1.5 }}>Tu base de datos está vacía. Puedes empezar en blanco, o subir un archivo de <strong>Respaldo completo</strong> si ya tienes datos para traer.</p>
      <input type="file" accept=".json" disabled={busy} onChange={(e) => cargar(e.target.files[0])} style={{ margin: "8px 0 14px" }} />
      {msg && <div style={{ fontSize: 13.5, marginBottom: 12, color: msg.startsWith("Listo") ? "#2F8F6B" : "#C0432F" }}>{msg}</div>}
      <button style={{ ...btn, background: "#fff", border: "1px solid #D8DEE2", color: "#182228", fontWeight: 500 }} disabled={busy} onClick={empezarEnBlanco}>Empezar en blanco</button>
    </div>
  );
}

function Restaurar({ cerrar }) {
  const [json, setJson] = useState(null); const [nombre, setNombre] = useState(""); const [modo, setModo] = useState("productos");
  const [msg, setMsg] = useState(""); const [busy, setBusy] = useState(false); const [ok, setOk] = useState(false);
  async function elegir(f) {
    if (!f) return; setMsg("");
    try { const j = JSON.parse(await f.text()); setJson(j); setNombre(f.name); if (!j.claves || !Array.isArray(j.claves.productos)) setMsg("Este archivo no trae productos."); }
    catch (e) { setJson(null); setMsg("No se pudo leer el archivo."); }
  }
  async function aplicar() {
    if (!json || !json.claves || !Array.isArray(json.claves.productos)) return;
    const txt = modo === "productos" ? `Se reemplazará SOLO el inventario por los ${json.claves.productos.length} productos del archivo.` : "Se reemplazará TODO (productos, ventas, compras, clientes, configuración, numeración) por lo que trae el archivo. Lo que se haya hecho en la web después de ese respaldo se perderá.";
    if (!window.confirm(txt + "\n\nAntes se descargará una copia de lo que hay hoy. ¿Continuar?")) return;
    setBusy(true); setMsg("");
    try { await copiaDelServidor(); await restaurarDesdeArchivo(json, modo); setOk(true); setMsg("Listo. Recargando…"); setTimeout(() => window.location.reload(), 1200); }
    catch (e) { setMsg("No se pudo restaurar: " + (e.message || e)); setBusy(false); }
  }
  const n = json && json.claves && Array.isArray(json.claves.productos) ? json.claves.productos.length : 0;
  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.45)", zIndex: 100, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
      <div style={{ background: "#fff", borderRadius: 10, padding: 24, maxWidth: 460, width: "100%", maxHeight: "90vh", overflow: "auto" }}>
        <h3 style={{ margin: "0 0 8px", color: "#182228" }}>Restaurar desde un respaldo</h3>
        <p style={{ fontSize: 13.5, color: "#5F717C", margin: "0 0 12px" }}>Sube un archivo de <strong>Respaldo completo</strong>. Antes de reemplazar nada, se descarga una copia de lo que hay hoy.</p>
        <input type="file" accept=".json" disabled={busy} onChange={(e) => elegir(e.target.files[0])} />
        {json && n > 0 && (
          <div style={{ marginTop: 12, fontSize: 13.5 }}>
            <div style={{ marginBottom: 8 }}><strong>{nombre}</strong>: {n} productos, {(json.claves.ventas || []).length} facturas de venta.</div>
            <label style={{ display: "block", marginBottom: 6 }}><input type="radio" checked={modo === "productos"} onChange={() => setModo("productos")} /> Solo el inventario (deja intactas las ventas y demás datos de la web)</label>
            <label style={{ display: "block" }}><input type="radio" checked={modo === "todo"} onChange={() => setModo("todo")} /> Todo (reemplaza todos los datos de la web por los del archivo)</label>
          </div>
        )}
        {msg && <div style={{ marginTop: 10, fontSize: 13.5, color: ok ? "#2F8F6B" : "#C0432F" }}>{msg}</div>}
        <div style={{ display: "flex", gap: 8, marginTop: 16 }}>
          <button style={{ ...btn, width: "auto", flex: 1, opacity: json && n > 0 && !busy ? 1 : 0.5 }} disabled={!json || n === 0 || busy} onClick={aplicar}>{busy ? "Restaurando…" : "Restaurar"}</button>
          <button style={{ ...btn, width: "auto", background: "#fff", border: "1px solid #D8DEE2", color: "#182228", fontWeight: 500 }} disabled={busy} onClick={cerrar}>Cancelar</button>
        </div>
      </div>
    </div>
  );
}

function Raiz() {
  const [sesion, setSesion] = useState(undefined);
  const [fase, setFase] = useState("sesion"); // sesion | verificando | primera | app | vendedor
  const [perfil, setPerfil] = useState({ rol: "admin", nombre: "" });
  const [restaurando, setRestaurando] = useState(false);
  useEffect(() => {
    supabase.auth.getSession().then(({ data }) => setSesion(data.session));
    const { data: sub } = supabase.auth.onAuthStateChange((_e, s) => setSesion(s));
    return () => sub.subscription.unsubscribe();
  }, []);
  useEffect(() => {
    if (!sesion) { setFase("sesion"); return; }
    instalarAlmacen(); setFase("verificando");
    obtenerPerfil().then((p) => {
      setPerfil(p);
      if (p.rol === "vendedor") { setFase("vendedor"); return; }
      hayDatos().then((h) => setFase(h ? "app" : "primera")).catch(() => setFase("app"));
    });
  }, [sesion && sesion.user && sesion.user.id]);
  if (sesion === undefined) return <div style={{ padding: 40 }}>Cargando…</div>;
  if (!sesion) return <Login />;
  if (fase === "verificando") return <div style={{ padding: 40 }}>Conectando con la base de datos…</div>;
  if (fase === "vendedor") return <VendedorApp usuarioId={sesion.user.id} nombre={perfil.nombre} correo={sesion.user.email} cerrarSesion={() => supabase.auth.signOut()} />;
  if (fase === "primera") return <Primera listo={() => setFase("app")} />;
  return (
    <>
      <App />
      <style>{"@media (max-width: 820px){ .srtf-flotantes{ position: static !important; justify-content: center !important; padding: 12px 0 calc(12px + env(safe-area-inset-bottom)); background: #EEF1F2; } }"}</style>
      <div className="srtf-flotantes" style={{ position: "fixed", right: 12, bottom: 12, zIndex: 50, display: "flex", gap: 6 }}>
        <button onClick={() => setRestaurando(true)} style={{ background: "#0B1F3A", color: "#C3CDD3", border: "none", borderRadius: 6, padding: "6px 10px", fontSize: 12, cursor: "pointer", opacity: 0.85 }}>Restaurar respaldo</button>
        <button onClick={() => supabase.auth.signOut()} title={sesion.user.email} style={{ background: "#0B1F3A", color: "#C3CDD3", border: "none", borderRadius: 6, padding: "6px 10px", fontSize: 12, cursor: "pointer", opacity: 0.85 }}>Cerrar sesión</button>
      </div>
      {restaurando && <Restaurar cerrar={() => setRestaurando(false)} />}
    </>
  );
}

function SinConfig() {
  return <div style={caja}><h2>Falta configurar</h2><p>Define <code>VITE_SUPABASE_URL</code> y <code>VITE_SUPABASE_ANON_KEY</code> en las variables de entorno y vuelve a publicar.</p></div>;
}

createRoot(document.getElementById("root")).render(configurado ? <Raiz /> : <SinConfig />);
