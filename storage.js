import { createClient } from "@supabase/supabase-js";
import { mergeValue } from "./merge.js";

// Se limpia el URL: sin comillas, espacios ni rutas extra (por ejemplo /rest/v1 o /dashboard/...). Solo cuenta el dominio.
function limpiarUrl(v) {
  if (!v) return v;
  const t = String(v).trim().replace(/^["']|["']$/g, "");
  try { return new URL(t).origin; } catch (e) { return t; }
}
const url = limpiarUrl(import.meta.env.VITE_SUPABASE_URL);
const anon = import.meta.env.VITE_SUPABASE_ANON_KEY ? String(import.meta.env.VITE_SUPABASE_ANON_KEY).trim().replace(/^["']|["']$/g, "") : import.meta.env.VITE_SUPABASE_ANON_KEY;
export const configurado = !!(url && anon);
export const supabase = configurado ? createClient(url, anon, { auth: { persistSession: true, autoRefreshToken: true } }) : null;

const PROTEGIDAS = new Set(["srtf-productos", "srtf-clientes", "srtf-proveedores", "srtf-usuarios", "srtf-categorias"]);
const vistos = new Map(); // key -> { version, value } lo último que este navegador leyó o guardó

async function leer(key) {
  const { data, error } = await supabase.from("kv").select("value,version").eq("key", key).maybeSingle();
  if (error) throw new Error((error.code ? error.code + ": " : "") + (error.message || "error de lectura"));
  return data;
}

export function instalarAlmacen() {
  window.storage = {
    async get(key) {
      let row, ultimo;
      for (let i = 0; i < 4; i++) { // reintenta ante fallos momentáneos de red antes de rendirse
        try { row = await leer(key); ultimo = null; break; } catch (e) { ultimo = e; await new Promise((r) => setTimeout(r, 400 * (i + 1))); }
      }
      if (ultimo) throw ultimo;
      if (!row) { vistos.set(key, { version: 0, value: null }); return null; }
      vistos.set(key, { version: row.version, value: row.value });
      return { key, value: row.value };
    },
    async set(key, value, _shared, forzar) {
      for (let intento = 0; intento < 6; intento++) {
        const actual = await leer(key);
        const base = vistos.get(key);
        let aGuardar = value;
        if (actual) {
          if (!forzar && PROTEGIDAS.has(key)) {
            // Freno de emergencia: estas listas no se pueden dejar con menos de la mitad de lo que ya hay guardado.
            try {
              const antes = JSON.parse(actual.value), despues = JSON.parse(value);
              if (Array.isArray(antes) && Array.isArray(despues) && antes.length >= 20 && despues.length < antes.length * 0.5) {
                throw new Error("Bloqueado por seguridad: guardar dejaría " + key + " con " + despues.length + " registros en vez de " + antes.length + ". Recarga la página.");
              }
            } catch (e) { if (String(e.message).startsWith("Bloqueado")) throw e; }
          }
          if (!forzar && base && base.version !== actual.version) aGuardar = mergeValue(key, base.value, value, actual.value);
          const { data, error } = await supabase.from("kv").update({ value: aGuardar, version: actual.version + 1, updated_at: new Date().toISOString() })
            .eq("key", key).eq("version", actual.version).select("version");
          if (error) throw error;
          if (data && data.length) { vistos.set(key, { version: actual.version + 1, value: aGuardar }); return { key, value: aGuardar }; }
        } else {
          const { error } = await supabase.from("kv").insert({ key, value, version: 1 });
          if (!error) { vistos.set(key, { version: 1, value }); return { key, value }; }
          if (error.code !== "23505") throw error; // 23505 = otro la creó antes: reintentar
        }
      }
      throw new Error("No se pudo guardar tras varios intentos");
    },
    async delete() { return null; },
    // Lista de vendedores registrados (solo la puede leer el administrador).
    async vendedores() {
      const { data, error } = await supabase.from("perfiles").select("user_id,nombre,rol").eq("rol", "vendedor");
      if (error) return [];
      return data || [];
    },
    // Lista las llaves que empiezan con un prefijo (la usa el administrador para leer los pedidos de los vendedores).
    async list(prefix) {
      if (!prefix) return { keys: [] };
      const { data, error } = await supabase.from("kv").select("key").like("key", prefix.replace(/[%_]/g, "") + "%");
      if (error) throw error;
      return { keys: (data || []).map((r) => r.key) };
    },
  };
}

// Rol de la sesión actual: "vendedor" si el administrador lo registró en la tabla perfiles; en cualquier otro caso "admin".
export async function obtenerPerfil() {
  try {
    const { data: u } = await supabase.auth.getUser();
    const id = u && u.user ? u.user.id : null;
    if (!id) return { rol: "admin", nombre: "" };
    // Se filtra por el id de la sesión: el administrador puede leer TODOS los perfiles y sin filtro recibiría el de un vendedor.
    const { data, error } = await supabase.from("perfiles").select("rol,nombre").eq("user_id", id).maybeSingle();
    if (error || !data) return { rol: "admin", nombre: "" };
    return { rol: data.rol === "vendedor" ? "vendedor" : "admin", nombre: data.nombre || "" };
  } catch (e) { return { rol: "admin", nombre: "" }; }
}

export async function hayDatos() {
  // Hay datos si existe CUALQUIER registro guardado (productos, clientes, configuración, etc.), no solo productos.
  const { data, error } = await supabase.from("kv").select("key").limit(1);
  if (error) throw new Error((error.code ? error.code + ": " : "") + (error.message || "error de lectura"));
  return !!(data && data.length);
}

// Carga un respaldo exportado desde la versión anterior (campo "claves") y lo escribe en el servidor.
export async function restaurarRespaldo(json) {
  const claves = json && json.claves;
  if (!claves) throw new Error("Este archivo no trae el campo 'claves'. Expórtalo de nuevo desde la versión más reciente (botón 'Respaldo completo').");
  const map = { productos: "srtf-productos", clientes: "srtf-clientes", proveedores: "srtf-proveedores", ventas: "srtf-ventas", cotizaciones: "srtf-cotizaciones", devoluciones: "srtf-devoluciones", compras: "srtf-compras", egresos: "srtf-egresos", recibos: "srtf-recibos", config: "srtf-config", empresa: "srtf-empresa", numeracion: "srtf-numeracion", plantilla: "srtf-plantilla", usuarios: "srtf-usuarios", pricing: "srtf-pricing", categorias: "srtf-categorias", operativa: "srtf-operativa", importaciones: "srtf-importaciones", cajas: "srtf-cajas" };
  let n = 0;
  for (const [k, kv] of Object.entries(map)) {
    if (claves[k] === undefined) continue;
    await window.storage.set(kv, JSON.stringify(claves[k]));
    n++;
  }
  return n;
}

// Descarga todo lo que hay hoy en el servidor (para tener copia antes de reemplazar algo).
export async function copiaDelServidor() {
  const { data, error } = await supabase.from("kv").select("key,value,version");
  if (error) throw error;
  const claves = {};
  for (const r of data) { try { claves[r.key] = JSON.parse(r.value); } catch (e) { claves[r.key] = r.value; } }
  const blob = new Blob([JSON.stringify({ formato: "copia-servidor", generado: new Date().toISOString(), claves })], { type: "application/json" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `copia-antes-de-restaurar-${new Date().toISOString().slice(0, 16).replace(":", "")}.json`;
  document.body.appendChild(a); a.click(); a.remove();
}

// modo "productos": solo reemplaza el inventario. modo "todo": reemplaza todos los grupos de datos del respaldo.
export async function restaurarDesdeArchivo(json, modo) {
  const c = json && json.claves;
  if (!c || !Array.isArray(c.productos)) throw new Error("El archivo no trae productos. Usa un Respaldo completo.");
  if (modo === "productos") {
    await window.storage.set("srtf-productos", JSON.stringify(c.productos), false, true);
    return 1;
  }
  const map = { productos: "srtf-productos", clientes: "srtf-clientes", proveedores: "srtf-proveedores", ventas: "srtf-ventas", cotizaciones: "srtf-cotizaciones", devoluciones: "srtf-devoluciones", compras: "srtf-compras", egresos: "srtf-egresos", recibos: "srtf-recibos", config: "srtf-config", empresa: "srtf-empresa", numeracion: "srtf-numeracion", plantilla: "srtf-plantilla", usuarios: "srtf-usuarios", pricing: "srtf-pricing", categorias: "srtf-categorias", operativa: "srtf-operativa", importaciones: "srtf-importaciones", cajas: "srtf-cajas" };
  let n = 0;
  for (const [k, kv] of Object.entries(map)) {
    if (c[k] === undefined) continue;
    await window.storage.set(kv, JSON.stringify(c[k]), false, true);
    n++;
  }
  return n;
}
