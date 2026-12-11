/* Categorías de material (armamento, óptica, telecomunicaciones…) para las tres secciones.
   Activos bélicos: por el código CIMAGE (los 4 primeros dígitos) y, donde el código mezcla cosas, por el nombre.
   Vestuario y munición: por el nombre del artículo.
   Íconos: Tabler Icons (licencia MIT, https://tabler.io/icons), dibujos de línea guardados aquí para funcionar sin internet. */
(function (raiz, fabrica) {
  if (typeof module === 'object' && module.exports) module.exports = fabrica();
  else raiz.Categorias = fabrica();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const TRAZOS = {
    'antenna': ["M20 4v8","M16 4.5v7","M12 5v16","M8 5.5v5","M4 6v4","M20 8h-16"],
    'backpack': ["M5 18v-6a6 6 0 0 1 6 -6h2a6 6 0 0 1 6 6v6a3 3 0 0 1 -3 3h-8a3 3 0 0 1 -3 -3z","M10 6v-1a2 2 0 1 1 4 0v1","M9 21v-4a2 2 0 0 1 2 -2h2a2 2 0 0 1 2 2v4","M11 10h2"],
    'binoculars': ["M7 16m-3 0a3 3 0 1 0 6 0a3 3 0 1 0 -6 0","M17 16m-3 0a3 3 0 1 0 6 0a3 3 0 1 0 -6 0","M16.346 9.17l-.729 -1.261c-.16 -.248 -1.056 -.203 -1.117 .091l-.177 1.38","M19.761 14.813l-2.84 -5.133c-.189 -.31 -.592 -.68 -1.421 -.68c-.828 0 -1.5 .448 -1.5 1v6","M7.654 9.17l.729 -1.261c.16 -.249 1.056 -.203 1.117 .091l.177 1.38","M4.239 14.813l2.84 -5.133c.189 -.31 .592 -.68 1.421 -.68c.828 0 1.5 .448 1.5 1v6"],
    'bomb': ["M15.349 5.349l3.301 3.301a1.2 1.2 0 0 1 0 1.698l-.972 .972a7.5 7.5 0 1 1 -5 -5l.972 -.972a1.2 1.2 0 0 1 1.698 0z","M17 7l1.293 -1.293a2.414 2.414 0 0 0 .707 -1.707a1 1 0 0 1 1 -1h1","M7 13a3 3 0 0 1 3 -3"],
    'book': ["M3 19a9 9 0 0 1 9 0a9 9 0 0 1 9 0","M3 6a9 9 0 0 1 9 0a9 9 0 0 1 9 0","M3 6l0 13","M12 6l0 13","M21 6l0 13"],
    'building-bank': ["M3 21l18 0","M3 10l18 0","M5 6l7 -3l7 3","M4 10l0 11","M20 10l0 11","M8 14l0 3","M12 14l0 3","M16 14l0 3"],
    'chart-arcs-3': ["M12 12m-1 0a1 1 0 1 0 2 0a1 1 0 1 0 -2 0","M7 12a5 5 0 1 0 5 -5","M6.29 18.957a9 9 0 1 0 5.71 -15.957"],
    'crosshair': ["M4 8v-2a2 2 0 0 1 2 -2h2","M4 16v2a2 2 0 0 0 2 2h2","M16 4h2a2 2 0 0 1 2 2v2","M16 20h2a2 2 0 0 0 2 -2v-2","M9 12l6 0","M12 9l0 6"],
    'first-aid-kit': ["M8 8v-2a2 2 0 0 1 2 -2h4a2 2 0 0 1 2 2v2","M4 8m0 2a2 2 0 0 1 2 -2h12a2 2 0 0 1 2 2v8a2 2 0 0 1 -2 2h-12a2 2 0 0 1 -2 -2z","M10 14h4","M12 12v4"],
    'flame': ["M12 12c2 -2.96 0 -7 -1 -8c0 3.038 -1.773 4.741 -3 6c-1.226 1.26 -2 3.24 -2 5a6 6 0 1 0 12 0c0 -1.532 -1.056 -3.94 -2 -5c-1.786 3 -2.791 3 -4 2z"],
    'layout-grid': ["M4 4m0 1a1 1 0 0 1 1 -1h4a1 1 0 0 1 1 1v4a1 1 0 0 1 -1 1h-4a1 1 0 0 1 -1 -1z","M14 4m0 1a1 1 0 0 1 1 -1h4a1 1 0 0 1 1 1v4a1 1 0 0 1 -1 1h-4a1 1 0 0 1 -1 -1z","M4 14m0 1a1 1 0 0 1 1 -1h4a1 1 0 0 1 1 1v4a1 1 0 0 1 -1 1h-4a1 1 0 0 1 -1 -1z","M14 14m0 1a1 1 0 0 1 1 -1h4a1 1 0 0 1 1 1v4a1 1 0 0 1 -1 1h-4a1 1 0 0 1 -1 -1z"],
    'package': ["M12 3l8 4.5l0 9l-8 4.5l-8 -4.5l0 -9l8 -4.5","M12 12l8 -4.5","M12 12l0 9","M12 12l-8 -4.5","M16 5.25l-8 4.5"],
    'rocket': ["M4 13a8 8 0 0 1 7 7a6 6 0 0 0 3 -5a9 9 0 0 0 6 -8a3 3 0 0 0 -3 -3a9 9 0 0 0 -8 6a6 6 0 0 0 -5 3","M7 14a6 6 0 0 0 -3 6a6 6 0 0 0 6 -3","M15 9m-1 0a1 1 0 1 0 2 0a1 1 0 1 0 -2 0"],
    'school': ["M22 9l-10 -4l-10 4l10 4l10 -4v6","M6 10.6v5.4a6 3 0 0 0 12 0v-5.4"],
    'shield': ["M12 3a12 12 0 0 0 8.5 3a12 12 0 0 1 -8.5 15a12 12 0 0 1 -8.5 -15a12 12 0 0 0 8.5 -3"],
    'shirt': ["M15 4l6 2v5h-3v8a1 1 0 0 1 -1 1h-10a1 1 0 0 1 -1 -1v-8h-3v-5l6 -2a3 3 0 0 0 6 0"],
    'shovel': ["M17 4l3 3","M18.5 5.5l-8 8","M8.276 11.284l4.44 4.44a.968 .968 0 0 1 0 1.369l-2.704 2.704a4.108 4.108 0 0 1 -5.809 -5.81l2.704 -2.703a.968 .968 0 0 1 1.37 0z"],
    'target': ["M12 12m-1 0a1 1 0 1 0 2 0a1 1 0 1 0 -2 0","M12 12m-5 0a5 5 0 1 0 10 0a5 5 0 1 0 -10 0","M12 12m-9 0a9 9 0 1 0 18 0a9 9 0 1 0 -18 0"],
    'tent': ["M11 14l4 6h6l-9 -16l-9 16h6l4 -6"],
    'tool': ["M7 10h3v-3l-3.5 -3.5a6 6 0 0 1 8 8l6 6a2 2 0 0 1 -3 3l-6 -6a6 6 0 0 1 -8 -8l3.5 3.5"],
    'truck': ["M7 17m-2 0a2 2 0 1 0 4 0a2 2 0 1 0 -4 0","M17 17m-2 0a2 2 0 1 0 4 0a2 2 0 1 0 -4 0","M5 17h-2v-11a1 1 0 0 1 1 -1h9v12m-4 0h6m4 0h2v-6h-8m0 -5h5l3 5"],
  };

  function icono(nombre) {
    const trazos = TRAZOS[nombre] || TRAZOS.package;
    return '<svg class="ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
      trazos.map((d) => '<path d="' + d + '"/>').join('') + '</svg>';
  }

  // Orden en que se muestran los botones; «corto» es el texto del botón en el teléfono
  const LISTAS = {
    activos: [
      { id: 'armamento', nombre: 'Armamento', corto: 'Armamento', icono: 'target' },
      { id: 'optica', nombre: 'Óptica y visión nocturna', corto: 'Óptica', icono: 'binoculars' },
      { id: 'telecom', nombre: 'Telecomunicaciones', corto: 'Telecom.', icono: 'antenna' },
      { id: 'ingenieros', nombre: 'Ingenieros y explosivos', corto: 'Ingenieros', icono: 'shovel' },
      { id: 'vehiculos', nombre: 'Vehículos y remolques', corto: 'Vehículos', icono: 'truck' },
      { id: 'talleres', nombre: 'Talleres y herramientas', corto: 'Talleres', icono: 'tool' },
      { id: 'intendencia', nombre: 'Intendencia y campaña', corto: 'Intendencia', icono: 'tent' },
      { id: 'proteccion', nombre: 'Protección individual', corto: 'Protección', icono: 'shield' },
      { id: 'instruccion', nombre: 'Instrucción y simuladores', corto: 'Instrucción', icono: 'school' },
      { id: 'manuales', nombre: 'Manuales', corto: 'Manuales', icono: 'book' },
      { id: 'museo', nombre: 'Museo', corto: 'Museo', icono: 'building-bank' },
      { id: 'otros', nombre: 'Otros', corto: 'Otros', icono: 'package' }
    ],
    vestuario: [
      { id: 'proteccion', nombre: 'Protección', corto: 'Protección', icono: 'shield' },
      { id: 'vivac', nombre: 'Vivac y campaña', corto: 'Vivac', icono: 'backpack' },
      { id: 'combate', nombre: 'Equipo de combate', corto: 'Eq. combate', icono: 'first-aid-kit' },
      { id: 'vestuario', nombre: 'Vestuario', corto: 'Vestuario', icono: 'shirt' },
      { id: 'otros', nombre: 'Otros', corto: 'Otros', icono: 'package' }
    ],
    municion: [
      { id: 'portatiles', nombre: 'Armas portátiles', corto: 'Portátiles', icono: 'crosshair' },
      { id: 'morteros', nombre: 'Morteros', corto: 'Morteros', icono: 'chart-arcs-3' },
      { id: 'antitanque', nombre: 'Antitanque y 40 mm', corto: 'Antitanque', icono: 'rocket' },
      { id: 'granadas', nombre: 'Granadas y señales', corto: 'Granadas', icono: 'bomb' },
      { id: 'instruccion', nombre: 'Instrucción y fogueo', corto: 'Fogueo', icono: 'flame' },
      { id: 'otros', nombre: 'Otros', corto: 'Otros', icono: 'package' }
    ]
  };

  const normal = (s) => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase();

  function deActivo(a) {
    const n = normal(a.nombre);
    const codigo = String(a.cimage || '').replace(/\D/g, '');
    // El CIMAGE a veces viene sin el 0 inicial (103054361-7): se completa a 10 dígitos
    const g = codigo ? Number(codigo.padStart(10, '0').slice(0, 4)) : -1;
    if (/MUSEO/.test(n) || (g >= 5200 && g < 5300)) return 'museo';
    if (g >= 5000 && g < 5100) return 'instruccion';
    if (g >= 5100 && g < 5200) return 'manuales';
    if (/SPIKE/.test(n)) return 'armamento';
    if (/BALISTIC|\bCASCO|CHALECO|SPBC/.test(n)) return 'proteccion';
    if (/\bMIRA\b|VISOR|BINOCULAR|TELESCOPI|NOCTURN|LASER|GONIOMETRO|BRUJ|GPS|TELEMETRO|MONOCULAR/.test(n)) return 'optica';
    if (g >= 0 && g < 300) return 'armamento';
    if (g >= 300 && g < 400 || g === 2003 || g === 2004) return 'vehiculos';
    if (g >= 500 && g < 510 || g >= 4900 && g < 5000 || g >= 1005 && g <= 1099) return 'armamento';
    if (g >= 900 && g < 1000 || g >= 9000) return 'telecom';
    if (g >= 600 && g < 900) return 'ingenieros';
    if (g >= 1000 && g < 1005 || g >= 1900 && g < 2000 || g >= 510 && g < 520) return 'optica';
    if (g >= 1405 && g <= 1412 || g >= 1480 && g < 1490) return 'intendencia';
    if (g >= 1400 && g < 1500 || g >= 2100 && g < 2200 || g >= 4500 && g < 4900) return 'talleres';
    // Sin código o con un código que no está en la lista: por el nombre
    if (/FUSIL|PISTOL|AMETR|SUBAM|MORTERO|ESCOPETA|LANZA|CARABINA|YATAG|CORVO/.test(n)) return 'armamento';
    if (/RADIO|CABLE|TELEF|BATERI|ANTENA/.test(n)) return 'telecom';
    if (/CAMION|CAMIONETA|JEEP|REMOLQUE|BUS\b|MINIBUS|AUTO\b|AMBULANCIA/.test(n)) return 'vehiculos';
    if (/EXPLOS|PALA|PICOTA|HACHA|CHUZO/.test(n)) return 'ingenieros';
    if (/HERRAM|LLAVE|COMPRESOR|GATO|GATA|ESMERIL/.test(n)) return 'talleres';
    return 'otros';
  }

  function deVestuario(a) {
    const n = normal(a.nombre);
    if (/CASCO|CHALECO|BALISTIC|ANTIPARRA|RODILLERA|CODERA|GUANTE|PROTECC/.test(n)) return 'proteccion';
    if (/PONCHO|SACO DE DORMIR|CARPA|MOCHILA|HIDRATACION|COLCHONETA|FRAZADA/.test(n)) return 'vivac';
    if (/ARNES|IFAK|PORTA|CINTUR|TORNIQUETE|BOTIQUIN/.test(n)) return 'combate';
    if (/TENIDA|BOTA|CUBREBOTA|PANTALON|CHAQUETA|POLERA|GORRO|CALCET|PARKA|BUZO|CAMISA|ZAPAT/.test(n)) return 'vestuario';
    return 'otros';
  }

  function deMunicion(m) {
    const n = normal(m.nombre);
    if (/BOMBA|MORTERO/.test(n)) return 'morteros';
    if (/FOGUEO|MARCADOR|POSTON|SUBCAL|EJERCICIO|SALVA/.test(n)) return 'instruccion';
    if (/LANZACOHETE|AT4|LAW|106|40 ?X ?46|COHETE|SPIKE|MISIL|84 ?MM/.test(n)) return 'antitanque';
    if (/GRANADA|BENGALA|CAPSULA|SENAL|HUMO|PETARDO|DETONA|MECHA/.test(n)) return 'granadas';
    if (/CARTUCHO|CAL\b|CAL\.|MM/.test(n)) return 'portatiles';
    return 'otros';
  }

  // Id de la categoría de un artículo según la sección (clase del Excel)
  function de(articulo, clase) {
    if (clase === 'municion') return deMunicion(articulo);
    if (clase === 'vestuario') return deVestuario(articulo);
    return deActivo(articulo);
  }

  function lista(clase) { return LISTAS[clase] || LISTAS.activos; }
  function datos(clase, id) { return lista(clase).find((c) => c.id === id) || lista(clase)[lista(clase).length - 1]; }

  return { de, lista, datos, icono };
});
