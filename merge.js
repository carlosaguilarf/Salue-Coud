// Fusión de tres vías para listas con "id": base = lo último que ESTE navegador leyó/guardó,
// mine = lo que este navegador quiere guardar, theirs = lo que hay ahora en el servidor.
// Así, si dos cajeros guardan facturas a la vez, ninguna se pierde, y el stock se ajusta por diferencia.
export function mergeValue(key, baseStr, mineStr, theirsStr) {
  let base, mine, theirs;
  try { base = baseStr == null ? null : JSON.parse(baseStr); mine = JSON.parse(mineStr); theirs = JSON.parse(theirsStr); } catch (e) { return mineStr; }
  const esLista = (a) => Array.isArray(a) && a.every((x) => x && typeof x === "object" && x.id != null);
  if (!esLista(mine) || !esLista(theirs) || (base != null && !esLista(base))) return mineStr; // objetos de configuración: gana lo último guardado
  if (base == null) base = theirs;
  const baseMap = new Map(base.map((x) => [x.id, x]));
  const mineMap = new Map(mine.map((x) => [x.id, x]));
  const out = new Map(theirs.map((x) => [x.id, x]));
  for (const [id, b] of baseMap) if (!mineMap.has(id)) out.delete(id); // yo lo borré
  for (const [id, m] of mineMap) {
    const b = baseMap.get(id);
    const t = out.get(id);
    if (!b) { out.set(id, m); continue; }                       // lo creé yo
    if (JSON.stringify(b) === JSON.stringify(m)) continue;       // yo no lo toqué: queda lo del servidor
    if (!t) { continue; }                                        // otro lo borró y yo lo había editado: se respeta el borrado
    const nuevo = { ...t, ...m };
    if (key === "srtf-productos" && typeof m.stock === "number" && typeof b.stock === "number" && typeof t.stock === "number") {
      nuevo.stock = t.stock + (m.stock - b.stock);               // el stock se mueve por diferencia, no se pisa
    }
    out.set(id, nuevo);
  }
  return JSON.stringify([...out.values()]);
}
