// Compara dos cargas del mismo Excel del S-4 (la anterior y la nueva) y dice qué cambió.
// Funciona en el navegador (window.Comparar) y en node (require) para las pruebas.
(function (raiz) {
  'use strict';

  const normal = (t) => String(t == null ? '' : t).toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Z0-9]+/g, ' ').trim();
  // El CIMAGE a veces viene sin el 0 inicial: se completa a 10 dígitos
  const codigo = (a) => { const d = String(a.cimage || '').replace(/\D/g, ''); return d ? d.padStart(10, '0') : ''; };
  // Munición: el S-4 escribe el mismo nombre de varias formas («CARTUCHO 7,62X51» / «CARTUCHOS 7,62 X 51 MM», «LAW» / «LOW»)
  const parecido = (a) => normal(a.nombre).replace(/(\d) ?X ?(\d)/g, '$1X$2').replace(/(\d)MM\b/g, '$1').split(' ')
    .filter((p) => !/^(MM|CAL|DE|PARA)$/.test(p)).map((p) => (p === 'LOW' ? 'LAW' : p.replace(/S$/, ''))).join(' ');
  const articulos = (d) => (d && (d.clase === 'municion' ? d.municiones : d.activos)) || [];

  // Junta las filas repetidas (mismo código y nombre) en una sola, sumando sus cantidades
  function juntar(datos) {
    const mapa = new Map();
    for (const a of articulos(datos)) {
      const clave = codigo(a) + '|' + normal(a.nombre);
      const v = mapa.get(clave);
      if (!v) { mapa.set(clave, { ...a, reparto: { ...(a.reparto || {}) } }); continue; }
      for (const k of ['total', 'cargo', 'asignado', 'consumido', 'disponible']) if (a[k] != null) v[k] = (v[k] || 0) + a[k];
      for (const [u, n] of Object.entries(a.reparto || {})) v.reparto[u] = (v.reparto[u] || 0) + n;
    }
    return mapa;
  }

  // Empareja los artículos: primero por código y nombre; lo que sobra, por código o por nombre si no hay dudas
  function emparejar(anterior, nuevo) {
    const antes = juntar(anterior);
    const ahora = juntar(nuevo);
    const pares = [];
    for (const [clave, b] of [...ahora]) {
      if (antes.has(clave)) { pares.push([antes.get(clave), b]); antes.delete(clave); ahora.delete(clave); }
    }
    for (const llave of [codigo, (a) => normal(a.nombre), ...(nuevo.clase === 'municion' ? [parecido] : [])]) {
      const porLlave = (mapa) => {
        const g = new Map();
        for (const [clave, a] of mapa) { const k = llave(a); if (k) g.set(k, (g.get(k) || []).concat([[clave, a]])); }
        return g;
      };
      const ga = porLlave(antes);
      const gb = porLlave(ahora);
      for (const [k, lb] of gb) {
        const la = ga.get(k);
        if (!la || la.length !== 1 || lb.length !== 1) continue;
        pares.push([la[0][1], lb[0][1]]);
        antes.delete(la[0][0]);
        ahora.delete(lb[0][0]);
      }
    }
    for (const b of ahora.values()) pares.push([null, b]);
    for (const a of antes.values()) pares.push([a, null]);
    return pares;
  }

  // Lista de cambios: { tipo: sube|baja|mueve|nuevo|falta|otro, articulo, antes, ahora, unidades, datos }
  function comparar(anterior, nuevo) {
    const esMunicion = nuevo.clase === 'municion';
    const cuanto = (a) => (a ? (esMunicion ? a.disponible : a.total) || 0 : 0);
    const otros = esMunicion ? [['asignado', 'Asignado'], ['consumido', 'Consumido'], ['conAutorizacion', 'Con autorización'], ['sinAutorizacion', 'Sin autorización']] : [['cargo', 'Cargo']];
    const cambios = [];
    for (const [a, b] of emparejar(anterior, nuevo)) {
      const antes = cuanto(a);
      const ahora = cuanto(b);
      const ra = (a && a.reparto) || {};
      const rb = (b && b.reparto) || {};
      const unidades = [...new Set([...Object.keys(ra), ...Object.keys(rb)])]
        .map((u) => ({ unidad: u, antes: ra[u] || 0, ahora: rb[u] || 0 })).filter((x) => x.antes !== x.ahora);
      const datos = a && b ? otros.filter(([k]) => (a[k] != null && b[k] != null) || /^(cargo|asignado|consumido)$/.test(k)).filter(([k]) => (a[k] || 0) !== (b[k] || 0)).map(([k, nombre]) => ({ clave: k, nombre, antes: a[k] || 0, ahora: b[k] || 0 })) : [];
      const tipo = !a ? 'nuevo' : !b ? 'falta' : ahora > antes ? 'sube' : ahora < antes ? 'baja' : unidades.length ? 'mueve' : datos.length ? 'otro' : null;
      if (tipo) cambios.push({ tipo, articulo: b || a, antes, ahora, unidades, datos });
    }
    return cambios.sort((x, y) => (x.articulo.fila || 0) - (y.articulo.fila || 0));
  }

  // Qué Excel queda como «anterior» al cargar uno nuevo. Volver a cargar el mismo no borra la comparación que había.
  function elegirAnterior(actual, anterior, nuevo) {
    if (!actual) return anterior || null;
    const mismoArchivo = actual.archivo === nuevo.archivo && actual.fechaDatos === nuevo.fechaDatos && nuevo.clase !== 'municion';
    if (mismoArchivo || !comparar(actual, nuevo).length) return anterior || null;
    const { movimientos, combustible, ...resto } = actual;
    return resto;
  }

  const api = { comparar, elegirAnterior };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else raiz.Comparar = api;
})(this);
