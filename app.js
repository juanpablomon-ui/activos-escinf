// Activos ESCINF: pantalla para consultar el material y equipo del Excel del S-4.
(function () {
  'use strict';

  // Cada Excel se guarda por separado (la clave de activos es la de siempre, para no perder lo ya cargado)
  const CLAVES = { activos: 'activos_escinf_datos', vestuario: 'activos_escinf_vestuario', municion: 'activos_escinf_municion' };
  const LIBROS = {
    activos: { nombre: 'activos bélicos', ejemplo: 'DISTRIBUCIÓN ACTIVOS BÉLICOS ESCINF S-4 22OCT2026.xlsx' },
    vestuario: { nombre: 'vestuario y equipo', ejemplo: 'CUADRO DISTRIBUCIÓN VEST Y EQUIPO ESCINF 2026.xlsx' },
    municion: { nombre: 'munición', ejemplo: 'CUADROS MUNICIÓN AL 30OCT.xlsx' }
  };
  // El Excel que estaba cargado antes, para ver qué cambió
  const SUFIJO_ANTERIOR = '_anterior';
  const CLAVE_LIBRO = 'activos_escinf_libro';
  const DIAS_LIMITE = 15; // pasado este plazo, la información se considera vieja
  const REVISTA = {
    revistado: { texto: 'Revistado', punto: '🟠' },
    no_revistado: { texto: 'No revistado', punto: '🟡' },
    por_revistar: { texto: 'Por revistar', punto: '🟢' }
  };

  const $ = (id) => document.getElementById(id);
  const estado = { libros: { activos: null, vestuario: null, municion: null }, anteriores: { activos: null, vestuario: null, municion: null }, libro: 'activos', datos: null, tipoCambio: '', cat: '', catMun: '', vista: 'buscar' };
  // Categoría de un artículo (armamento, óptica…) y botones para filtrar por ella
  const catDe = (a) => Categorias.de(a, estado.datos.clase);
  const infoCat = (id) => Categorias.datos(estado.datos.clase, id);
  const etiquetaCat = (a) => { const c = infoCat(catDe(a)); return `<span class="cat-txt">${Categorias.icono(c.icono)}${esc(c.nombre)}</span>`; };
  function botonesCats(articulos, actual, todos) {
    const cuenta = {};
    articulos.forEach((a) => { const id = catDe(a); cuenta[id] = (cuenta[id] || 0) + 1; });
    const cats = Categorias.lista(estado.datos.clase).filter((c) => cuenta[c.id]);
    if (cats.length < 2) return '';
    return `<button class="cat ${actual ? '' : 'activo'}" data-cat="">${Categorias.icono('layout-grid')}<span>${todos}</span><b>${articulos.length}</b></button>` +
      cats.map((c) => `<button class="cat ${actual === c.id ? 'activo' : ''}" data-cat="${c.id}" title="${esc(c.nombre)}">${Categorias.icono(c.icono)}<span>${esc(c.corto)}</span><b>${cuenta[c.id]}</b></button>`).join('');
  }

  const normal = (t) => String(t || '').toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
  const esc = (t) => String(t == null ? '' : t).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const miles = (n) => Number(n || 0).toLocaleString('es-CL');
  const dia = (iso) => new Date(iso).toLocaleDateString('es-CL');

  // ---------- Antigüedad de la información ----------
  // Días desde la fecha de los datos (última modificación del Excel); los datos cargados antes de esta versión usan la fecha de carga
  function antiguedad(datos) {
    const fecha = datos.fechaDatos || datos.cargado;
    const dias = Math.max(0, Math.floor((Date.now() - new Date(fecha)) / 86400000));
    return { fecha, dias, vieja: dias > DIAS_LIMITE, origen: datos.origenFecha || 'día en que se cargó' };
  }
  const textoDias = (n) => (n === 0 ? 'de hoy' : n === 1 ? 'de ayer' : `de hace ${n} días`);

  // ---------- Guardar / recuperar ----------
  function guardar(clase, datos) {
    try { localStorage.setItem(CLAVES[clase], JSON.stringify(datos)); } catch (e) { /* sin memoria: igual se muestra */ }
  }
  function recuperar(clase) {
    try { return JSON.parse(localStorage.getItem(CLAVES[clase]) || 'null'); } catch (e) { return null; }
  }
  function guardarAnterior(clase, datos) {
    try { localStorage.setItem(CLAVES[clase] + SUFIJO_ANTERIOR, JSON.stringify(datos)); } catch (e) { /* sin memoria: igual se muestra */ }
  }
  function recuperarAnterior(clase) {
    try { return JSON.parse(localStorage.getItem(CLAVES[clase] + SUFIJO_ANTERIOR) || 'null'); } catch (e) { return null; }
  }
  function recordarLibro() {
    try { localStorage.setItem(CLAVE_LIBRO, estado.libro); } catch (e) { /* no importa */ }
  }

  // ---------- Cargar el Excel ----------
  function cargarArchivo(archivo) {
    if (!archivo) return;
    const lector = new FileReader();
    lector.onload = () => {
      try {
        const libro = XLSX.read(new Uint8Array(lector.result), { type: 'array', cellStyles: true });
        const datos = LeerExcel.leer(XLSX, libro, archivo.name, archivo.lastModified);
        const clase = datos.clase || 'activos';
        const anterior = Comparar.elegirAnterior(estado.libros[clase], estado.anteriores[clase], datos);
        const hayNuevos = !!anterior && anterior !== estado.anteriores[clase];
        guardar(clase, datos);
        if (hayNuevos) guardarAnterior(clase, anterior);
        estado.libros[clase] = datos;
        estado.anteriores[clase] = anterior;
        // si el Excel trae cambios, se muestran de inmediato
        if (hayNuevos) estado.vista = 'cambios';
        cambiarLibro(clase);
      } catch (e) {
        alert('No pude leer el Excel.\n\n' + e.message);
      }
    };
    lector.readAsArrayBuffer(archivo);
  }

  // ---------- Mostrar ----------
  function pintarLibros() {
    document.querySelectorAll('#libros button').forEach((b) => {
      const d = estado.libros[b.dataset.libro];
      const a = d && antiguedad(d);
      b.classList.toggle('activo', b.dataset.libro === estado.libro);
      b.classList.toggle('vieja', !!(a && a.vieja));
      b.querySelector('small').textContent = !d ? '(sin cargar)' : (a.vieja ? '⚠️ ' : '🟢 ') + a.dias + ' d';
      b.title = !d ? 'Aún no se carga este Excel' : `Información ${textoDias(a.dias)} (${dia(a.fecha)})`;
    });
  }

  // Aviso rojo sobre la pantalla cuando la información de la sección tiene más de 15 días
  function pintarAvisoViejo() {
    const d = estado.datos;
    const a = d && antiguedad(d);
    $('avisoViejo').hidden = !(a && a.vieja);
    if (!a || !a.vieja) return;
    $('avisoViejo').innerHTML = `<b>⚠️ Información de hace ${a.dias} días.</b>
      El Excel es del ${dia(a.fecha)} (${esc(a.origen)}) y pasaron más de ${DIAS_LIMITE} días.
      Pida al S-4 el Excel actualizado y cárguelo con <b>📂 Cargar Excel</b>.`;
  }

  // Cuadro con cuándo se cargó cada Excel y de qué fecha es su información
  function cuadroFechas() {
    const mayuscula = (t) => t.charAt(0).toUpperCase() + t.slice(1);
    const filas = Object.keys(LIBROS).map((clase) => {
      const d = estado.libros[clase];
      const nombre = mayuscula(LIBROS[clase].nombre);
      if (!d) return `<tr><td>${esc(nombre)}</td><td colspan="4" class="nota">Sin cargar</td></tr>`;
      const a = antiguedad(d);
      return `<tr class="${a.vieja ? 'fila-vieja' : ''}"><td>${esc(nombre)}<br><small class="nota">${esc(d.archivo)}</small></td>
        <td>${dia(a.fecha)}<br><small class="nota">${esc(a.origen)}</small></td>
        <td>${dia(d.cargado)}</td>
        <td class="num">${a.dias}</td>
        <td>${a.vieja ? '🔴 Vieja: pedir Excel nuevo' : '🟢 Al día'}</td></tr>`;
    }).join('');
    return `<div class="bloque-alerta"><h3>📅 Excel cargados</h3>
      <p class="nota">La información se marca en rojo si tiene más de ${DIAS_LIMITE} días.</p>
      <div class="tabla-scroll"><table><thead><tr><th>Sección</th><th>Información del</th><th>Cargado el</th><th>Días</th><th>Estado</th></tr></thead>
      <tbody>${filas}</tbody></table></div></div>`;
  }

  // Pasa a la sección elegida: muestra sus datos o, si aún no se carga su Excel, la bienvenida
  function cambiarLibro(clase) {
    estado.libro = clase;
    recordarLibro();
    pintarLibros();
    // al cambiar de Excel, los filtros vuelven a cero
    $('busqueda').value = '';
    $('filtroRevista').value = '';
    $('filtroNota').value = '';
    $('busquedaMun').value = '';
    $('filtroMun').value = '';
    const datos = estado.libros[clase];
    if (datos) { mostrarDatos(datos); return; }
    estado.datos = null;
    $('avisoViejo').hidden = true;
    $('bienvenida').hidden = false;
    $('pestanas').hidden = true;
    $('imprimir').hidden = true;
    document.querySelectorAll('.vista').forEach((s) => { s.hidden = true; });
    $('bienvenidaTitulo').textContent = 'Cargue el Excel de ' + LIBROS[clase].nombre;
    $('bienvenidaEjemplo').textContent = LIBROS[clase].ejemplo;
    $('fuente').textContent = 'Material y equipo de la Escuela de Infantería';
  }

  function mostrarDatos(original) {
    const datos = LeerExcel.conSaldo(original);
    estado.datos = datos;
    estado.cat = '';
    estado.catMun = '';
    estado.tipoCambio = '';
    pintarCambios();
    $('bienvenida').hidden = true;
    $('pestanas').hidden = false;
    $('imprimir').hidden = false;
    const a = antiguedad(datos);
    $('fuente').textContent = `${datos.archivo || 'Excel cargado'} · información del ${dia(a.fecha)} · cargado el ${dia(datos.cargado)}`;
    pintarAvisoViejo();
    // Pestañas: la munición tiene su propia vista; las demás, buscar y por unidad
    const pestana = (v) => document.querySelector(`#pestanas [data-vista="${v}"]`);
    const esMunicion = datos.clase === 'municion';
    pestana('municion').hidden = !esMunicion;
    pestana('buscar').hidden = esMunicion;
    pestana('unidades').hidden = esMunicion;
    if (esMunicion) {
      pestana('movimientos').hidden = true;
      pestana('combustible').hidden = true;
      pintarMunicion();
      pintarAlertas();
      irA(['alertas', 'cambios'].includes(estado.vista) ? estado.vista : 'municion');
      return;
    }
    $('busqueda').placeholder = 'Escriba lo que busca: ' +
      (datos.clase === 'vestuario' ? 'casco, mochila, carpa, botas…' : 'fusil, galil, radio, casco, camioneta…');

    const sel = $('filtroUnidad');
    sel.innerHTML = '<option value="">Todas las unidades</option>' +
      datos.unidades.map((u) => `<option value="${esc(u)}">${esc(u)}</option>`).join('');
    // Filtros que solo se muestran si el Excel trae esa información
    $('filtroRevista').hidden = !datos.activos.some((a) => a.revista);
    $('filtroNota').hidden = !datos.activos.some((a) => a.nota);
    if ($('filtroRevista').hidden) $('filtroRevista').value = '';
    if ($('filtroNota').hidden) $('filtroNota').value = '';
    // Pestañas de hojas que este Excel no trae
    pestana('movimientos').hidden = !datos.movimientos.filas.length;
    pestana('combustible').hidden = !datos.combustible.filas.length;
    if (pestana(estado.vista).hidden) estado.vista = 'buscar';

    pintarResumen();
    pintarCats();
    pintarLista();
    pintarUnidades();
    pintarTabla($('tablaMovimientos'), datos.movimientos, ['CANTIDAD']);
    pintarTabla($('tablaCombustible'), datos.combustible, ['CANTIDAD']);
    pintarAlertas();
    irA(estado.vista);
  }

  // ---------- Cambios entre el Excel anterior y el actual ----------
  const CAMBIOS = {
    sube: { signo: '▲', texto: 'Subió' },
    baja: { signo: '▼', texto: 'Bajó' },
    mueve: { signo: '⇄', texto: 'Se movió' },
    nuevo: { signo: '＋', texto: 'Nuevo' },
    falta: { signo: '✕', texto: 'Ya no está' },
    otro: { signo: '•', texto: 'Otro dato' }
  };
  const paso = (x) => `${miles(x.antes)} → ${miles(x.ahora)}`;

  function pintarCambios() {
    const d = estado.datos;
    const previo = LeerExcel.conSaldo(estado.anteriores[d.clase || 'activos']);
    const lista = previo ? Comparar.comparar(previo, d) : [];
    $('nCambios').textContent = lista.length || '';
    if (!previo) {
      $('cambios').innerHTML = `<div class="bloque-alerta"><h3>🔄 Todavía no hay con qué comparar</h3>
        <p>Cuando cargue el próximo Excel de ${LIBROS[d.clase || 'activos'].nombre}, aquí verá qué subió, qué bajó y qué cambió de unidad.</p>
        <p class="nota">Si quiere verlo ahora, cargue primero un Excel anterior y después el más nuevo.</p></div>`;
      return;
    }
    const fa = antiguedad(previo).fecha;
    const fb = antiguedad(d).fecha;
    const alReves = new Date(fb) < new Date(fa);
    const cuenta = {};
    lista.forEach((c) => { cuenta[c.tipo] = (cuenta[c.tipo] || 0) + 1; });
    const boton = (id, n, texto) => `<button class="cat ${estado.tipoCambio === id ? 'activo' : ''}" data-cambio="${id}"><strong class="cb-${id}">${n}</strong><span>${texto}</span></button>`;
    const nuevas = d.unidades ? d.unidades.filter((u) => !(previo.unidades || []).includes(u)) : [];
    const quitadas = d.unidades ? (previo.unidades || []).filter((u) => !d.unidades.includes(u)) : [];
    const columnas = [nuevas.length ? 'aparecen ' + nuevas.join(', ') : '', quitadas.length ? 'ya no están ' + quitadas.join(', ') : ''].filter(Boolean).join('; ');
    const esMunicion = d.clase === 'municion';
    const tit = esMunicion ? titulosMunicion(d) : esVestuario() ? { cargo: 'CARGO' } : {};
    $('cambios').innerHTML = `<div class="bloque-alerta"><b>${lista.length} cambio${lista.length === 1 ? '' : 's'}</b> entre el ${dia(fa)} y el ${dia(fb)}
        <div class="nota">Antes: ${esc(previo.archivo)}<br>Ahora: ${esc(d.archivo)}</div>
        ${alReves ? '<div class="alerta-txt">⚠️ El último Excel que cargó es más antiguo que el anterior: los cambios se leen al revés.</div>' : ''}
        ${columnas ? `<div class="alerta-txt">⚠️ Cambiaron las unidades del Excel: ${esc(columnas)}. Si solo cambió el nombre, el material aparece como movido.</div>` : ''}</div>
      ${lista.length ? `<div class="cats">${boton('', lista.length, 'Todos')}${Object.keys(CAMBIOS).filter((t) => cuenta[t]).map((t) => boton(t, cuenta[t], CAMBIOS[t].signo + ' ' + CAMBIOS[t].texto)).join('')}</div>` : '<p>Los dos Excel traen las mismas cantidades. 👍</p>'}
      <div class="lista">${lista.filter((c) => !estado.tipoCambio || c.tipo === estado.tipoCambio).map((c) => {
        const dif = c.ahora - c.antes;
        const t = CAMBIOS[c.tipo];
        const explica = {
          sube: `${miles(dif)} más`,
          baja: `${miles(-dif)} menos`,
          mueve: 'El total es el mismo, cambió la distribución',
          nuevo: 'No estaba en el Excel anterior',
          falta: 'Estaba en el Excel anterior y ahora no aparece',
          otro: esMunicion ? `${esc(tit.disponible)} no cambió` : 'La distribución no cambió'
        }[c.tipo];
        const detalle = c.unidades.map((u) => `<span class="etiqueta">${esc(u.unidad)}: <b>${paso(u)}</b></span>`)
          .concat(c.datos.map((x) => `<span class="etiqueta">${esc(tit[x.clave] || x.nombre)}: <b>${paso(x)}</b></span>`)).join('');
        return `<div class="item cambio">
          <div><div class="tipo cb-${c.tipo}">${t.signo} ${t.texto}</div><div class="nombre">${esc(c.articulo.nombre)}</div></div>
          <div class="total"><b>${c.antes === c.ahora ? miles(c.ahora) : paso(c)}</b><small>${esMunicion ? esc(tit.disponible) : esVestuario() ? (d.almacen ? 'CARGO' : 'suma de las unidades') : 'en total'}</small></div>
          ${detalle ? `<div class="reparto">${detalle}</div>` : ''}
          <div class="nota explica">${explica}</div></div>`;
      }).join('')}</div>`;
  }

  // ---------- Munición ----------
  // Títulos de las columnas tal como vienen en el Excel (los de aquí son para lo cargado antes de la 1.6.2)
  const TITULOS_MUNICION = { asignado: 'Asignación de consumo 2026', consumido: 'Total consumido', disponible: 'MUNICIÓN DISPONIBLE' };
  const TITULOS_AUTORIZACION = { asignado: 'AUTORIZACIÓN CONSUMO 2026', consumido: 'CONSUMIDO A LA FECHA',
    conAutorizacion: 'DISPONIBLE CON AUTORIZACIÓN DE CONSUMO 2026', sinAutorizacion: 'MUNICIÓN SIN AUTORIZACIÓN DE CONSUMO (DIVEDUC)', disponible: 'STOCK SIGLE' };
  const titulosMunicion = (d) => ({ ...(d.municiones.some((m) => m.conAutorizacion != null) ? TITULOS_AUTORIZACION : TITULOS_MUNICION), ...d.titulos });

  // Cuentas de cada munición: % consumido, lo que falta consumir y si alcanza lo disponible
  function cuentasMunicion(m) {
    const pct = m.asignado ? m.consumido / m.asignado : null;
    const falta = Math.max(0, m.asignado - m.consumido);
    return {
      pct,
      falta,
      noAlcanza: m.asignado > 0 && falta > m.disponible,
      descuadre: m.sumaActividades !== m.consumido
    };
  }
  const porc = (x) => (x == null ? '—' : Math.round(x * 100) + '%');

  function pintarMunicion() {
    const d = estado.datos;
    const tit = titulosMunicion(d);
    $('corteMun').innerHTML = `${esc(d.titulo || 'Situación de munición')}.<br>
      «Falta por consumir» lo calcula la app: ${esc(tit.asignado)} menos ${esc(tit.consumido)}.`;
    const asignadas = d.municiones.filter((m) => m.asignado > 0);
    const asignado = asignadas.reduce((s, m) => s + m.asignado, 0);
    const consumido = asignadas.reduce((s, m) => s + Math.min(m.consumido, m.asignado), 0);
    const pendientes = asignadas.filter((m) => cuentasMunicion(m).falta).length;
    const noAlcanza = asignadas.filter((m) => cuentasMunicion(m).noAlcanza).length;
    $('resumenMun').innerHTML = [
      [d.municiones.length, 'tipos de munición'],
      [asignadas.length, 'con ' + esc(tit.asignado)],
      [porc(asignado ? consumido / asignado : 0), esc(tit.consumido) + ' (% de ' + esc(tit.asignado) + ')'],
      [pendientes, 'falta por consumir'],
      [noAlcanza, 'no alcanza ' + esc(tit.disponible)],
      [d.municiones.filter((m) => m.disponible > 0).length, 'con ' + esc(tit.disponible)]
    ].map(([n, t]) => `<div class="cifra"><b>${n}</b><span>${t}</span></div>`).join('');
    pintarListaMunicion();
  }

  function pintarListaMunicion() {
    const d = estado.datos;
    const tit = titulosMunicion(d);
    // Los filtros y el orden también usan los títulos del Excel
    const opcion = (id, valor, t) => { document.querySelector(`#${id} option[value="${valor}"]`).textContent = t; };
    opcion('filtroMun', 'asignada', 'Con ' + tit.asignado);
    opcion('filtroMun', 'no_alcanza', '⚠️ No alcanza ' + tit.disponible);
    opcion('filtroMun', 'disponible', 'Con ' + tit.disponible);
    opcion('ordenMun', 'disponible', 'Mayor ' + tit.disponible + ' primero');
    const palabras = normal($('busquedaMun').value).split(/\s+/).filter(Boolean);
    const filtro = $('filtroMun').value;
    let lista = d.municiones.map((m) => ({ m, c: cuentasMunicion(m) })).filter(({ m, c }) => {
      if (filtro === 'asignada' && !m.asignado) return false;
      if (filtro === 'pendiente' && !c.falta) return false;
      if (filtro === 'no_alcanza' && !c.noAlcanza) return false;
      if (filtro === 'disponible' && !m.disponible) return false;
      if (filtro === 'nota' && !m.nota) return false;
      if (estado.catMun && catDe(m) !== estado.catMun) return false;
      const texto = normal(m.nombre + ' ' + m.nota + ' ' + infoCat(catDe(m)).nombre);
      return palabras.every((p) => texto.includes(p));
    });
    const orden = $('ordenMun').value;
    if (orden === 'falta') lista.sort((x, y) => y.c.falta - x.c.falta);
    if (orden === 'porcentaje') lista.sort((x, y) => (x.c.pct ?? 9) - (y.c.pct ?? 9));
    if (orden === 'disponible') lista.sort((x, y) => y.m.disponible - x.m.disponible);
    $('catsMun').innerHTML = botonesCats(d.municiones, estado.catMun, 'Todas');
    $('contadorMun').textContent = lista.length ? `${lista.length} tipo${lista.length === 1 ? '' : 's'} de munición` : 'No hay munición con esos filtros.';
    $('listaMun').innerHTML = lista.map(({ m, c }) => {
      const actividades = Object.entries(m.actividades)
        .map(([a, n]) => `<span class="etiqueta">${esc(a)}: <b>${miles(n)}</b></span>`).join('');
      const barra = m.asignado ? `<div class="consumo">
          <div class="fondo-barra"><div class="relleno" style="width:${Math.min(100, c.pct * 100)}%"></div></div>
          <div class="linea"><span>Falta por consumir <b>${miles(c.falta)}</b></span></div></div>` : '';
      // Cada columna del Excel con su título, en el mismo orden
      const columnas = `<dl class="columnas">${['asignado', 'consumido', 'conAutorizacion', 'sinAutorizacion'].filter((k) => m[k] != null)
        .map((k) => `<dt>${esc(tit[k])}</dt><dd>${miles(m[k])}${k === 'consumido' && m.asignado ? ` <small>(${porc(c.pct)})</small>` : ''}</dd>`).join('')}</dl>`;
      const avisos = [
        c.noAlcanza ? `⚠️ No alcanza: faltan ${miles(c.falta)} por consumir y ${esc(tit.disponible)} es ${miles(m.disponible)}` : '',
        c.descuadre ? `⚠️ Las actividades suman ${miles(m.sumaActividades)} pero «${esc(tit.consumido)}» dice ${miles(m.consumido)}` : ''
      ].filter(Boolean).map((t) => `<div class="alerta-txt">${t}</div>`).join('');
      return `<div class="item ${m.asignado ? (c.falta ? 'pendiente' : 'al-dia') : ''}">
        <div><div class="tipo">${etiquetaCat(m)}</div><div class="nombre">${resaltar(m.nombre, palabras)}</div></div>
        <div class="total"><b>${miles(m.disponible)}</b><small>${esc(tit.disponible)}</small></div>
        ${actividades ? `<div class="reparto">${actividades}</div>` : ''}
        ${columnas}
        ${barra}
        ${avisos}
        ${m.nota ? `<div class="nota-txt">📝 ${resaltar(m.nota, palabras)}</div>` : ''}
      </div>`;
    }).join('');
  }

  function alertasMunicion() {
    const d = estado.datos;
    const tit = titulosMunicion(d);
    const FALTA = 'Falta por consumir (cálculo de la app)';
    const con = d.municiones.map((m) => ({ m, c: cuentasMunicion(m) }));
    const bloques = [];
    const noAlcanza = con.filter((x) => x.c.noAlcanza);
    if (noAlcanza.length) {
      bloques.push(`<div class="bloque-alerta grave"><h3>⚠️ ${esc(tit.disponible)} no alcanza para lo que falta consumir (${noAlcanza.length})</h3>
        <p>Lo que falta consumir (${esc(tit.asignado)} menos ${esc(tit.consumido)}) es más que ${esc(tit.disponible)}: hay que pedirla o reprogramar.</p>
        ${tablaHTML({ titulos: ['Munición', tit.asignado, FALTA, tit.disponible],
          filas: noAlcanza.map(({ m, c }) => [m.nombre, miles(m.asignado), miles(c.falta), miles(m.disponible)]) }, [tit.asignado, 'FALTA', tit.disponible].map(normal))}</div>`);
    }
    const pendientes = con.filter((x) => x.c.falta);
    if (pendientes.length) {
      bloques.push(`<div class="bloque-alerta"><h3>🟠 Falta por consumir (${pendientes.length})</h3>
        <p>${esc(tit.asignado)} menos ${esc(tit.consumido)}.</p>
        ${tablaHTML({ titulos: ['Munición', tit.asignado, tit.consumido, '% consumo', FALTA],
          filas: pendientes.sort((x, y) => y.c.falta - x.c.falta).map(({ m, c }) => [m.nombre, miles(m.asignado), miles(m.consumido), porc(c.pct), miles(c.falta)]) },
        [tit.asignado, tit.consumido, '% CONSUMO', 'FALTA'].map(normal))}</div>`);
    }
    const descuadre = con.filter((x) => x.c.descuadre);
    if (descuadre.length) {
      bloques.push(`<div class="bloque-alerta grave"><h3>⚠️ ${esc(tit.consumido)} no cuadra con las actividades (${descuadre.length})</h3>
        <p>La suma de FOCO, FECOME, PEC, HBC y otros no es igual a la columna «${esc(tit.consumido)}». Revisar en el Excel.</p>
        ${tablaHTML({ titulos: ['Munición', 'Suma de actividades', tit.consumido],
          filas: descuadre.map(({ m }) => [m.nombre, miles(m.sumaActividades), miles(m.consumido)]) }, ['SUMA', normal(tit.consumido)])}</div>`);
    }
    const conNota = d.municiones.filter((m) => m.nota);
    if (conNota.length) {
      bloques.push(`<div class="bloque-alerta"><h3>📝 Observaciones del S-4 (${conNota.length})</h3>
        ${tablaHTML({ titulos: ['Munición', tit.disponible, 'Observación'], filas: conNota.map((m) => [m.nombre, miles(m.disponible), m.nota]) }, [normal(tit.disponible)])}</div>`);
    }
    return { html: bloques.join(''), cuenta: noAlcanza.length + descuadre.length };
  }

  function irA(vista) {
    estado.vista = vista;
    document.querySelectorAll('.vista').forEach((s) => { s.hidden = s.id !== 'vista-' + vista; });
    document.querySelectorAll('#pestanas button').forEach((b) => b.classList.toggle('activa', b.dataset.vista === vista));
  }

  // Cantidad que se considera según la unidad elegida
  function cantidad(a, unidad) { return unidad ? (a.reparto[unidad] || 0) : a.total; }

  function filtrados() {
    const unidad = $('filtroUnidad').value;
    const revista = $('filtroRevista').value;
    const conNota = $('filtroNota').value === 'si';
    const palabras = normal($('busqueda').value).split(/\s+/).filter(Boolean);
    let lista = estado.datos.activos.filter((a) => {
      if (unidad && !a.reparto[unidad]) return false;
      if (estado.cat && catDe(a) !== estado.cat) return false;
      if (revista && a.revista !== revista) return false;
      if (conNota && !a.nota) return false;
      const texto = normal(a.nombre + ' ' + a.tipo + ' ' + infoCat(catDe(a)).nombre + ' ' + a.cimage + ' ' + (a.nota || ''));
      return palabras.every((p) => texto.includes(p));
    });
    const orden = $('orden').value;
    if (orden === 'cantidad') lista = lista.slice().sort((x, y) => cantidad(y, unidad) - cantidad(x, unidad));
    if (orden === 'nombre') lista = lista.slice().sort((x, y) => x.nombre.localeCompare(y.nombre, 'es'));
    return lista;
  }

  // Vestuario: se usan los títulos del Excel; la suma de las unidades la calcula la app
  const SUMA_UNIDADES = 'Suma de las unidades (cálculo de la app)';
  const esVestuario = () => estado.datos.clase === 'vestuario';
  const cantidadVista = (a, unidad) => (esVestuario() && !unidad ? a.cargo : cantidad(a, unidad));
  const partesDe = (a, u) => ((a.partes || {})[u] || []).map(([t, n]) => `${t}: ${miles(n)}`).join(' · ');
  // De qué categoría es lo que el Excel anota en el almacén, p. ej. « · 2da categoría (II)»
  const categoriaAlmacen = (a) => ((a.partes || {})[estado.datos.almacen] || []).map(([t]) => ' · ' + t).join('');
  const textoDiferencia = (a) => (a.saldo != null
    ? `Quedan ${miles(a.saldo)} en ${estado.datos.almacen}, pero el Excel anota ${miles(a.anotado)}: ${miles(Math.abs(a.diferencia))} ${a.diferencia < 0 ? 'menos' : 'más'}`
    : esVestuario()
    ? `CARGO dice ${miles(a.cargo)} y las unidades suman ${miles(a.total)}: ${a.diferencia < 0 ? 'faltan' : 'sobran'} ${miles(Math.abs(a.diferencia))}`
    : `El cargo dice ${miles(a.cargo)} y lo distribuido suma ${miles(a.total)}`);

  function pintarResumen() {
    const d = estado.datos;
    const total = d.activos.reduce((s, a) => s + a.total, 0);
    const cifra = ([n, t]) => `<div class="cifra"><b>${n}</b><span>${t}</span></div>`;
    if (d.clase === 'vestuario') {
      // Una cifra por columna del Excel, con su título
      const enColumna = (u) => d.activos.reduce((s, a) => s + (a.reparto[u] || 0), 0);
      $('resumen').innerHTML = [
        [d.activos.length, 'artículos'],
        [miles(d.activos.reduce((s, a) => s + a.cargo, 0)), 'CARGO'],
        ...d.unidades.map((u) => [miles(enColumna(u)), esc(u)])
      ].map(cifra).join('');
      return;
    }
    const enCat = (id) => d.activos.filter((a) => catDe(a) === id).reduce((s, a) => s + a.total, 0);
    const armas = enCat('armamento');
    const vehiculos = enCat('vehiculos');
    const telecom = enCat('telecom');
    $('resumen').innerHTML = [
      [d.activos.length, 'clases de material distintas'],
      [miles(total), 'unidades en total'],
      [miles(armas), 'de armamento'],
      [miles(telecom), 'de telecomunicaciones'],
      [miles(vehiculos), 'vehículos y remolques'],
      [d.unidades.length, 'unidades / almacenes']
    ].map(cifra).join('');
  }

  function pintarCats() {
    $('cats').innerHTML = botonesCats(estado.datos.activos, estado.cat, estado.datos.clase === 'vestuario' ? 'Todos' : 'Todas');
  }

  function resaltar(texto, palabras) {
    let html = esc(texto);
    if (!palabras.length) return html;
    // Resalta respetando tildes: compara sobre el texto normalizado letra por letra
    const plano = normal(texto);
    const marcas = new Array(texto.length).fill(false);
    palabras.forEach((p) => {
      let i = plano.indexOf(p);
      while (i >= 0) { for (let k = i; k < i + p.length; k++) marcas[k] = true; i = plano.indexOf(p, i + 1); }
    });
    if (plano.length !== texto.length) return html;
    html = '';
    for (let k = 0; k < texto.length; k++) {
      const c = esc(texto[k]);
      if (marcas[k] && !marcas[k - 1]) html += '<mark>';
      html += c;
      if (marcas[k] && !marcas[k + 1]) html += '</mark>';
    }
    return html;
  }

  function pintarLista() {
    const unidad = $('filtroUnidad').value;
    const palabras = normal($('busqueda').value).split(/\s+/).filter(Boolean);
    const lista = filtrados();
    const suma = lista.reduce((s, a) => s + cantidadVista(a, unidad), 0);
    $('contador').textContent = lista.length
      ? `${lista.length} resultado${lista.length === 1 ? '' : 's'} · ${esVestuario() ? `${unidad || 'CARGO'}: ${miles(suma)}` : `${miles(suma)} unidades${unidad ? ' a cargo de ' + unidad : ''}`}`
      : 'No hay material con esos filtros.';
    $('lista').innerHTML = lista.map((a) => {
      const reparto = Object.entries(a.reparto).filter(([u]) => u !== estado.datos.almacen)
        .map(([u, n]) => `<span class="etiqueta ${u === unidad ? 'marcada' : ''}">${esc(u)}: <b>${miles(n)}</b>${partesDe(a, u) ? ` <small>${esc(partesDe(a, u))}</small>` : ''}</span>`).join('');
      const rev = a.revista ? `${REVISTA[a.revista].punto} ${REVISTA[a.revista].texto} · ` : '';
      const aviso = a.diferencia ? `<div class="alerta-txt">⚠ ${textoDiferencia(a)}</div>` : '';
      return `<button class="item ${a.revista || ''}" data-fila="${a.fila}">
        <div><div class="tipo">${rev}${etiquetaCat(a)}</div><div class="nombre">${resaltar(a.nombre, palabras)}</div></div>
        <div class="total"><b>${miles(cantidadVista(a, unidad))}</b><small>${esVestuario() ? esc(unidad || 'CARGO') : unidad ? 'en ' + esc(unidad) : 'en total'}</small></div>
        <div class="reparto">${reparto || `<span class="nota">${a.saldo != null ? 'Nada entregado' : 'Sin distribución'}</span>`}</div>
        ${a.saldo != null ? `<dl class="columnas"><dt>Entregado</dt><dd>${miles(a.entregado)}</dd><dt>Queda en ${esc(estado.datos.almacen + categoriaAlmacen(a))}</dt><dd>${miles(a.saldo)}</dd></dl>` : ''}
        ${aviso}
        ${a.nota ? `<div class="nota-txt">📝 ${resaltar(a.nota, palabras)}</div>` : ''}
      </button>`;
    }).join('');
  }

  function abrirFicha(fila) {
    const a = estado.datos.activos.find((x) => x.fila === fila);
    if (!a) return;
    const max = Math.max(1, ...Object.values(a.reparto));
    const barras = estado.datos.unidades.filter((u) => a.reparto[u]).map((u) => `
      <div class="barra-unidad"><span>${esc(u)}</span>
        <div class="fondo-barra"><div class="relleno" style="width:${(a.reparto[u] / max) * 100}%"></div></div>
        <span class="num">${miles(a.reparto[u])}</span></div>${u !== estado.datos.almacen && partesDe(a, u) ? `<div class="nota">${esc(u)}: ${esc(partesDe(a, u))}</div>` : ''}`).join('');
    // Movimientos OAL que nombran este material (por la palabra más distintiva)
    const mov = estado.datos.movimientos;
    const iNom = mov.titulos.findIndex((t) => normal(t) === 'NOMENCLATURA');
    const claves = normal(a.nombre).split(/[^A-Z0-9]+/).filter((p) => p.length >= 4 && !/^(FUSIL|CAL|MOD|PARA|CON)$/.test(p));
    const relacionados = iNom < 0 ? [] : mov.filas.filter((f) => claves.some((c) => normal(f[iNom]).includes(c)));
    $('fichaContenido').innerHTML = `
      <div class="tipo">${etiquetaCat(a)}</div>
      <h2>${esc(a.nombre)}</h2>
      <dl class="datos-ficha">
        ${a.saldo != null ? `<dt>CARGO</dt><dd><b>${miles(a.cargo)}</b></dd><dt>Entregado</dt><dd>${miles(a.entregado)}</dd>
        <dt>Queda en ${esc(estado.datos.almacen)}</dt><dd>${miles(a.saldo)}</dd>
        <dt>El Excel anota en ${esc(estado.datos.almacen)}</dt><dd>${miles(a.anotado)}${esc(categoriaAlmacen(a))}${a.diferencia ? `<div class="alerta-txt">${textoDiferencia(a)}</div>` : ''}</dd>`
    : esVestuario() ? `<dt>CARGO</dt><dd><b>${miles(a.cargo)}</b></dd><dt>${SUMA_UNIDADES}</dt><dd>${miles(a.total)}${a.diferencia ? `<div class="alerta-txt">${textoDiferencia(a)}</div>` : ''}</dd>`
    : `<dt>Total distribuido</dt><dd><b>${miles(a.total)}</b></dd>
        <dt>Cargo</dt><dd>${miles(a.cargo)}${a.diferencia ? ` <span class="alerta-txt">(diferencia ${miles(a.diferencia)})</span>` : ''}</dd>`}
        ${a.nota ? `<dt>Observación</dt><dd class="nota-txt">📝 ${esc(a.nota)}</dd>` : ''}
        ${estado.datos.clase === 'vestuario' ? '' : `<dt>CIMAGE</dt><dd>${esc(a.cimage) || '—'}</dd>
        <dt>Revista</dt><dd>${a.revista ? REVISTA[a.revista].punto + ' ' + REVISTA[a.revista].texto : 'Sin marca en el Excel'}</dd>`}
        <dt>En el Excel</dt><dd>N° ${esc(a.n) || '—'}, fila ${a.fila}</dd>
      </dl>
      <h3>¿Dónde está?</h3>
      ${barras || '<p class="nota">No está distribuido en ninguna unidad.</p>'}
      ${relacionados.length ? `<h3>Movimientos OAL relacionados</h3>${tablaHTML({ titulos: mov.titulos, filas: relacionados }, ['CANTIDAD'])}` : ''}`;
    $('ficha').showModal();
    $('ficha').scrollTop = 0;
  }

  function pintarUnidades() {
    const d = estado.datos;
    $('tarjetasUnidades').innerHTML = d.unidades.map((u) => {
      const suyos = d.activos.filter((a) => a.reparto[u]);
      // Cuánto tiene de cada categoría (al tocar una línea se ven esos artículos)
      const porCat = {};
      suyos.forEach((a) => { const k = catDe(a); porCat[k] = (porCat[k] || 0) + a.reparto[u]; });
      const lineas = Categorias.lista(d.clase).filter((c) => porCat[c.id])
        .map((c) => `<div class="linea-tipo" data-cat="${c.id}"><span>${Categorias.icono(c.icono)}${esc(c.nombre)}</span><b>${miles(porCat[c.id])}</b></div>`).join('');
      const total = suyos.reduce((s, a) => s + a.reparto[u], 0);
      const grupo = (d.grupos || {})[u];
      return `<button class="unidad ${suyos.length ? '' : 'vacia'}" data-unidad="${esc(u)}">
        ${grupo ? `<div class="grupo">${esc(grupo)}</div>` : ''}
        <h3>${esc(u)}</h3>
        <div class="nota">${esVestuario() ? `${suyos.length} artículos · ${miles(total)} en total` : `${suyos.length} clases de material · ${miles(total)} unidades`}</div>
        ${lineas}
      </button>`;
    }).join('');
  }

  function tablaHTML(tabla, columnasNumero) {
    if (!tabla || !tabla.filas.length) return '<p class="nota">Esta hoja no tiene datos.</p>';
    const esNum = tabla.titulos.map((t) => columnasNumero.some((c) => normal(t).startsWith(c)));
    return `<div class="tabla-scroll"><table><thead><tr>${tabla.titulos.map((t) => `<th>${esc(t)}</th>`).join('')}</tr></thead>
      <tbody>${tabla.filas.map((f) => `<tr>${tabla.titulos.map((_, i) => `<td class="${esNum[i] ? 'num' : ''}">${esc(f[i])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
  }
  function pintarTabla(destino, tabla, columnasNumero) { destino.innerHTML = tablaHTML(tabla, columnasNumero); }

  function pintarAlertas() {
    const d = estado.datos;
    if (d.clase === 'municion') {
      const m = alertasMunicion();
      const viejaM = antiguedad(d).vieja ? 1 : 0;
      $('listaAlertas').innerHTML = cuadroFechas() + (m.html || '<p>Sin otras alertas. 👍</p>');
      $('nAlertas').textContent = viejaM + m.cuenta || '';
      return;
    }
    const bloques = [];
    const conNota = d.activos.filter((a) => a.nota);
    if (conNota.length) {
      bloques.push(`<div class="bloque-alerta"><h3>📝 Observaciones del S-4 (${conNota.length})</h3>
        ${tablaHTML({ titulos: ['N°', 'Nomenclatura', 'Cantidad', 'Observación'],
          filas: conNota.map((a) => [a.n, a.nombre, miles(a.total), a.nota]) }, ['CANTIDAD'])}</div>`);
    }
    const conDiferencia = d.activos.filter((a) => a.diferencia);
    if (conDiferencia.length && d.almacen) {
      bloques.push(`<div class="bloque-alerta grave"><h3>⚠️ ${esc(d.almacen)} no cuadra (${conDiferencia.length})</h3>
        <p>Lo que queda en ${esc(d.almacen)} es CARGO menos lo entregado a las unidades. El Excel anota otra cantidad: revisar con el S-4.</p>
        ${tablaHTML({ titulos: ['N.°', 'NOMENCLATURA', 'CARGO', 'Entregado', 'Queda', 'Anotado en el Excel', 'Diferencia'],
          filas: conDiferencia.map((a) => [a.n, a.nombre, miles(a.cargo), miles(a.entregado), miles(a.saldo), miles(a.anotado), miles(a.diferencia)]) },
        ['CARGO', 'ENTREGADO', 'QUEDA', 'ANOTADO', 'DIFERENCIA'])}</div>`);
    } else if (conDiferencia.length) {
      bloques.push(`<div class="bloque-alerta grave"><h3>⚠️ ${esVestuario() ? 'CARGO distinto a la suma de las unidades' : 'Cargo distinto a lo distribuido'} (${conDiferencia.length})</h3>
        <p>La columna CARGO no coincide con la suma de las unidades. Revisar en el Excel.</p>
        ${tablaHTML({ titulos: esVestuario() ? ['N.°', 'NOMENCLATURA', 'CARGO', SUMA_UNIDADES, 'Diferencia'] : ['N°', 'Nomenclatura', 'Cargo', 'Distribuido', 'Diferencia'],
          filas: conDiferencia.map((a) => [a.n, a.nombre, miles(a.cargo), miles(a.total), miles(a.diferencia)]) }, ['CARGO', 'DISTRIBUIDO', 'SUMA', 'DIFERENCIA'])}</div>`);
    }
    const sinReparto = d.activos.filter((a) => !a.total);
    if (sinReparto.length) {
      bloques.push(`<div class="bloque-alerta"><h3>📭 Material sin unidad asignada (${sinReparto.length})</h3>
        ${tablaHTML({ titulos: ['N°', 'Nomenclatura', 'Cargo'], filas: sinReparto.map((a) => [a.n, a.nombre, miles(a.cargo)]) }, ['CARGO'])}</div>`);
    }
    const noRev = d.activos.filter((a) => a.revista === 'no_revistado' || a.revista === 'por_revistar');
    if (noRev.length) {
      bloques.push(`<div class="bloque-alerta"><h3>🟡 Material de guerra pendiente de revista (${noRev.length})</h3>
        ${tablaHTML({ titulos: ['N°', 'Nomenclatura', 'Estado', 'Cantidad'],
          filas: noRev.map((a) => [a.n, a.nombre, REVISTA[a.revista].texto, miles(a.total)]) }, ['CANTIDAD'])}</div>`);
    }
    const vieja = antiguedad(d).vieja ? 1 : 0;
    $('listaAlertas').innerHTML = cuadroFechas() + (bloques.join('') || '<p>Sin otras alertas. 👍</p>');
    $('nAlertas').textContent = vieja + conNota.length + conDiferencia.length + sinReparto.length || '';
  }

  // ---------- Eventos ----------
  $('archivo').addEventListener('change', (e) => { cargarArchivo(e.target.files[0]); e.target.value = ''; });
  $('imprimir').addEventListener('click', () => window.print());
  ['busqueda', 'filtroUnidad', 'filtroRevista', 'filtroNota', 'orden'].forEach((id) => $(id).addEventListener('input', pintarLista));
  ['busquedaMun', 'filtroMun', 'ordenMun'].forEach((id) => $(id).addEventListener('input', pintarListaMunicion));
  $('cats').addEventListener('click', (e) => {
    const b = e.target.closest('.cat');
    if (!b) return;
    estado.cat = b.dataset.cat;
    pintarCats();
    pintarLista();
  });
  $('catsMun').addEventListener('click', (e) => {
    const b = e.target.closest('.cat');
    if (!b) return;
    estado.catMun = b.dataset.cat;
    pintarListaMunicion();
  });
  $('lista').addEventListener('click', (e) => {
    const b = e.target.closest('.item');
    if (b) abrirFicha(Number(b.dataset.fila));
  });
  $('tarjetasUnidades').addEventListener('click', (e) => {
    const b = e.target.closest('.unidad');
    if (!b) return;
    $('filtroUnidad').value = b.dataset.unidad;
    $('busqueda').value = '';
    const linea = e.target.closest('.linea-tipo');
    estado.cat = linea ? linea.dataset.cat : '';
    pintarCats();
    pintarLista();
    irA('buscar');
  });
  $('pestanas').addEventListener('click', (e) => {
    const b = e.target.closest('button');
    if (b) irA(b.dataset.vista);
  });
  $('cambios').addEventListener('click', (e) => {
    const b = e.target.closest('[data-cambio]');
    if (b) { estado.tipoCambio = b.dataset.cambio; pintarCambios(); }
  });
  $('ficha').addEventListener('click', (e) => { if (e.target === $('ficha')) $('ficha').close(); });
  $('libros').addEventListener('click', (e) => {
    const b = e.target.closest('button');
    if (b && b.dataset.libro !== estado.libro) cambiarLibro(b.dataset.libro);
  });

  // Arrastrar el archivo sobre la página
  const zona = $('zonaCarga');
  document.addEventListener('dragover', (e) => { e.preventDefault(); zona.classList.add('encima'); });
  document.addEventListener('dragleave', () => zona.classList.remove('encima'));
  document.addEventListener('drop', (e) => {
    e.preventDefault();
    zona.classList.remove('encima');
    cargarArchivo(e.dataTransfer.files[0]);
  });

  for (const clase of Object.keys(CLAVES)) {
    const previos = recuperar(clase);
    if (previos && (previos.activos || previos.municiones)) estado.libros[clase] = previos;
    // Un cuadro de munición leído por error como vestuario (versiones hasta la 1.5) quedaba todo en cero: se descarta
    if (clase === 'vestuario' && previos && previos.activos && previos.activos.length && previos.activos.every((a) => !a.total && !a.cargo)) {
      estado.libros.vestuario = null;
      try { localStorage.removeItem(CLAVES.vestuario); } catch (e) { /* no importa */ }
    }
    const antes = recuperarAnterior(clase);
    if (antes && (antes.activos || antes.municiones)) estado.anteriores[clase] = antes;
  }
  let ultimo = 'activos';
  try { ultimo = localStorage.getItem(CLAVE_LIBRO) || 'activos'; } catch (e) { /* no importa */ }
  cambiarLibro(CLAVES[ultimo] ? ultimo : 'activos');
  window.ActivosESCINF = { mostrarDatos, cambiarLibro };

  // Instalable y sin internet (solo cuando se abre desde una dirección web, no como archivo)
  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).catch(() => {});
  }
})();
