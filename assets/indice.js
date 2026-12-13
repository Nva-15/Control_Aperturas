/*
 * Índice de búsqueda: convierte las hojas del Excel en registros de tienda
 * con campos normalizados, aunque cada año use otros nombres o posiciones de columna.
 */
(function () {
  'use strict';

  const { indiceColumna } = window.LectorXlsx;

  /** Mayúsculas, sin tildes y con espacios simples (para comparar). */
  function normalizar(s) {
    return String(s ?? '')
      .normalize('NFD').replace(/[̀-ͯ]/g, '')
      .toUpperCase().replace(/\s+/g, ' ').trim();
  }

  /*
   * Campos conocidos: se reconocen por el título de la columna (normalizado).
   * "alias" son los prefijos que se pueden usar en la búsqueda (ej. ip:10.90).
   */
  const CAMPOS = {
    base:        { titulo: 'Base',             re: /^BASE$/, alias: ['base'] },
    marca:       { titulo: 'Marca',            re: /^MARCA$/, alias: ['marca'] },
    local:       { titulo: 'Local',            re: /^NOMBRE LOCAL/, alias: ['local', 'tienda', 'nombre'] },
    formato:     { titulo: 'Formato',          re: /^FORMATO$/, alias: ['formato'] },
    fecha:       { titulo: 'Fecha apertura',   re: /^FECHA APERTURA/, alias: ['fecha'] },
    estadoAp:    { titulo: 'Estado apertura',  re: /^ESTADO APERTURA/, alias: [] },
    lugar:       { titulo: 'Lugar',            re: /^LUGAR$/, alias: ['lugar'] },
    avance:      { titulo: 'Avance',           re: /AVANCE/, alias: [] },
    direccion:   { titulo: 'Dirección',        re: /^DIRECCION/, alias: ['direccion'] },
    ip:          { titulo: 'Segmento de red',  re: /SEGMENTO DE RED/, alias: ['ip', 'red', 'segmento'] },
    vlan:        { titulo: 'VLAN 17',          re: /VLAN/, alias: ['vlan'] },
    aws:         { titulo: 'Código AWS',       re: /AWS/, alias: ['aws'] },
    tsist:       { titulo: 'Tienda Sistemas',  re: /^TIENDA SISTEMAS/, alias: ['sistemas', 'tsist'] },
    uint:        { titulo: 'Usuario interface', re: /USUARIO DE INTERFACE|USUARIO DE DOMINIO/, alias: ['interface', 'uint'] },
    radius:      { titulo: 'Radius (wifi)',    re: /RADIUS/, alias: ['radius'] },
    storenum:    { titulo: 'Storenum Pixel',   re: /STORENUM/, alias: ['storenum'] },
    pixel:       { titulo: 'Pixel',            re: /^PIXEL$/, alias: ['pixel'] },
    enlace:      { titulo: 'Tipo de enlace',   re: /^TIPO DE ENLACE/, alias: ['enlace'] },
    estEnlace:   { titulo: 'Estado enlace',    re: /^ESTADO ENLACE/, alias: [] },
    operador:    { titulo: 'Operador',         re: /NOMBRE OPERADOR/, alias: ['operador'] },
    monitoreo:   { titulo: 'Monitoreo NOC',    re: /^MONITOREO TIENDA/, alias: [] },
    sap:         { titulo: 'Código SAP',       re: /CODIGO TIENDA SAP|^CODIGO SAP/, alias: ['sap'] },
    usap:        { titulo: 'Usuario SAP',      re: /USUARIO SAP/, alias: ['usap'] },
    clog:        { titulo: 'Centro logístico', re: /CENTRO LOGISTICO/, alias: ['centro'] },
    cebe:        { titulo: 'CEBE/CECO/CEGE',   re: /CEBE/, alias: ['cebe', 'ceco'] },
    sunat:       { titulo: 'Código SUNAT',     re: /^CODIGO SUNAT/, alias: ['sunat'] },
    serie:       { titulo: 'Serie SUNAT',      re: /^SERIE SUNAT/, alias: ['serie'] },
    ubigeo:      { titulo: 'Ubigeo',           re: /UBIGEO/, alias: ['ubigeo'] },
    codint:      { titulo: 'Código internacional', re: /CODIGO INTERNACIONAL|CODIGO PJI/, alias: ['codint'] },
    usian:       { titulo: 'Usuario SIAN',     re: /USUARIO SIA[NM]/, alias: ['sian'] },
    correo:      { titulo: 'Correo',           re: /CORREO/, alias: ['correo'] },
    qimi:        { titulo: 'Usuario Qimi',     re: /QUIMI|QIMI/, alias: ['qimi'] },
    optimus:     { titulo: 'Usuario Optimus',  re: /OPTIMUS/, alias: ['optimus'] },
    proveedor:   { titulo: 'Proveedor',        re: /^PROVEEDOR$/, alias: ['proveedor'] },
  };

  /* Vistas de la tabla (columnas). La primera es la vista inicial. */
  const VISTAS = [
    { id: 'servidor', titulo: 'Servidor / Red', icono: 'bi-hdd-network',
      campos: ['base', 'marca', 'local', 'ip', 'vlan', 'aws', 'tsist', 'uint', 'storenum', 'radius', 'enlace', 'operador'] },
    { id: 'general', titulo: 'General', icono: 'bi-shop',
      campos: ['base', 'marca', 'local', 'formato', 'fecha', 'estadoAp', 'lugar', 'avance', 'direccion'] },
    { id: 'codigos', titulo: 'Códigos', icono: 'bi-upc-scan',
      campos: ['base', 'marca', 'local', 'sap', 'clog', 'cebe', 'sunat', 'serie', 'ubigeo', 'pixel', 'storenum', 'codint'] },
    { id: 'accesos', titulo: 'Accesos', icono: 'bi-key',
      campos: ['base', 'marca', 'local', 'usap', 'usian', 'correo', 'qimi', 'optimus', 'uint'] },
  ];

  /* Campos de la "ficha de servidor" que se destacan y copian juntos en el detalle */
  const FICHA_SERVIDOR = ['base', 'marca', 'local', 'ip', 'vlan', 'aws', 'tsist', 'uint', 'storenum', 'radius', 'sap', 'clog', 'pixel', 'enlace', 'operador', 'correo'];

  const ESTADOS = {
    curso:     { titulo: 'En curso',             insignia: 'ins-oro',   icono: 'bi-hourglass-split' },
    final:     { titulo: 'Finalizada',           insignia: 'ins-verde', icono: 'bi-check2-circle' },
    detenida:  { titulo: 'Detenida / Cancelada', insignia: 'ins-rojo',  icono: 'bi-pause-circle' },
    antigua:   { titulo: 'Copia antigua',        insignia: 'ins-gris',  icono: 'bi-archive' },
    otra:      { titulo: 'Otra hoja',            insignia: 'ins-azul',  icono: 'bi-table' },
  };

  function estadoDeHoja(nombre) {
    const n = normalizar(nombre);
    if (/OLD|\(\d\)|^HOJA\d*$/.test(n)) return 'antigua';
    if (/DETENIDA|CANC/.test(n)) return 'detenida';
    if (/FINALIZADA/.test(n)) return 'final';
    if (/^APERTURAS \d{4}$/.test(n)) return 'curso';
    return 'otra';
  }

  /* Columnas cuyo número es una fecha de Excel */
  const RE_FECHA = /FECHA|SOLICITUD A HELPDESK|ENTREGA EQUIPOS|DEVOLUCION EQUIPOS|INICIO DE OBRA|FIN DE OBRA|KICK OFF|FIN IMPLEMENTACION/;

  function fechaExcel(n) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000);
    return d;
  }
  function textoFecha(d) {
    return String(d.getUTCDate()).padStart(2, '0') + '/' + String(d.getUTCMonth() + 1).padStart(2, '0') + '/' + d.getUTCFullYear();
  }

  /** Valor tal como se muestra (fechas y porcentajes legibles). */
  function formatear(tituloNorm, valor) {
    const num = /^-?\d+(\.\d+)?(E-?\d+)?$/i.test(valor) ? Number(valor) : NaN;
    if (!isNaN(num)) {
      if (RE_FECHA.test(tituloNorm) && num > 20000 && num < 80000) return { texto: textoFecha(fechaExcel(num)), fecha: fechaExcel(num) };
      if (/AVANCE/.test(tituloNorm) && num >= 0 && num <= 1.5) return { texto: Math.round(num * 100) + ' %', numero: num };
      if (!Number.isInteger(num) && String(num).length > 8) return { texto: String(+num.toFixed(4)) };
    }
    return { texto: valor };
  }

  function marcaNormal(m) {
    return normalizar(m).replace('DUNKIN DONUTS', 'DUNKIN').replace('CHINA WOK', 'CHINAWOK').replace('PAPA JOHN\'S', 'PAPA JOHNS');
  }
  function numeroBase(b) {
    const m = /(\d+)/.exec(String(b ?? ''));
    return m ? String(+m[1]) : '';
  }

  /** Busca la fila de títulos: la que más coincide con columnas conocidas. */
  function filaTitulos(filas) {
    let mejor = null, puntaje = 0;
    for (const [num, celdas] of filas) {
      if (num > 10) continue;
      let p = 0, local = false;
      for (const v of celdas.values()) {
        const n = normalizar(v);
        if (/^(BASE|MARCA|NOMBRE LOCAL|FORMATO|FECHA APERTURA|DIRECCION)/.test(n)) p++;
        if (/^NOMBRE LOCAL/.test(n)) local = true;
      }
      // Sin "NOMBRE LOCAL" no es una hoja de tiendas (p. ej. tablas dinámicas por marca)
      if (local && p > puntaje) { puntaje = p; mejor = num; }
    }
    return puntaje >= 3 ? mejor : null;
  }

  function construir(libro) {
    const registros = [];
    const referencias = [];
    const hojas = [];

    for (const hoja of libro.hojas) {
      const nTitulos = filaTitulos(hoja.filas);
      const estado = nTitulos === null ? 'otra' : estadoDeHoja(hoja.nombre);
      const anioHoja = (/(20\d{2})/.exec(hoja.nombre) || [])[1] || '';
      const infoHoja = { nombre: hoja.nombre, oculta: hoja.oculta, estado, tienda: nTitulos !== null, cuenta: 0 };
      hojas.push(infoHoja);

      if (nTitulos === null) {
        // Hoja de referencia (tiempos, formatos, tablas dinámicas): se busca fila por fila
        for (const [num, celdas] of hoja.filas) {
          const texto = [...celdas.values()].join(' · ');
          if (!texto.trim()) continue;
          referencias.push({ hoja: hoja.nombre, oculta: hoja.oculta, fila: num, texto, norm: normalizar(texto) });
          infoHoja.cuenta++;
        }
        continue;
      }

      // Columnas: título, área (fila superior) y campo conocido
      const titulos = hoja.filas.get(nTitulos);
      const areas = hoja.filas.get(nTitulos - 1) || new Map();
      const columnas = [...titulos.keys()].sort((a, b) => indiceColumna(a) - indiceColumna(b));
      const areasOrden = [...areas.entries()]
        .filter(([, v]) => !/^[\d.\s]*$/.test(v))
        .sort((a, b) => indiceColumna(a[0]) - indiceColumna(b[0]));

      const defCols = columnas.map((col) => {
        const titulo = titulos.get(col).replace(/\s+/g, ' ').trim();
        const tNorm = normalizar(titulo);
        let area = '';
        for (const [c, v] of areasOrden) { if (indiceColumna(c) <= indiceColumna(col)) area = v.replace(/\s+/g, ' ').trim(); else break; }
        let campo = null;
        for (const [k, def] of Object.entries(CAMPOS)) { if (def.re.test(tNorm)) { campo = k; break; } }
        return { col, titulo, tNorm, area, campo };
      });

      // Evita que dos columnas se asignen al mismo campo (se queda la primera)
      const usados = new Set();
      for (const d of defCols) { if (d.campo) { if (usados.has(d.campo)) d.campo = null; else usados.add(d.campo); } }

      const colMarca = defCols.find((d) => d.campo === 'marca');
      const colLocal = defCols.find((d) => d.campo === 'local');
      const colAnio = defCols.find((d) => /^ANO APERTURA/.test(d.tNorm));

      for (const [num, celdas] of hoja.filas) {
        if (num <= nTitulos) continue;
        const marca = colMarca ? celdas.get(colMarca.col) : '';
        const local = colLocal ? celdas.get(colLocal.col) : '';
        if (!marca && !local) continue;
        if (marca && /^(TOTAL|MARCA)/i.test(marca)) continue;

        const campos = {};
        const datos = [];
        let textoBusqueda = hoja.nombre;
        for (const d of defCols) {
          const crudo = celdas.get(d.col);
          if (crudo === undefined) continue;
          const f = formatear(d.tNorm, crudo);
          const dato = { col: d.col, titulo: d.titulo, area: d.area, campo: d.campo, valor: f.texto, fecha: f.fecha, numero: f.numero };
          datos.push(dato);
          if (d.campo) campos[d.campo] = dato;
          textoBusqueda += ' ' + f.texto;
        }

        let anio = anioHoja;
        if (colAnio && /^20\d{2}$/.test(celdas.get(colAnio.col) || '')) anio = celdas.get(colAnio.col);
        else if (estado === 'detenida' && campos.fecha && campos.fecha.fecha) anio = String(campos.fecha.fecha.getUTCFullYear());

        registros.push({
          id: registros.length,
          hoja: hoja.nombre, oculta: hoja.oculta, estado, fila: num, anio,
          campos, datos,
          marcaNorm: marcaNormal(campos.marca ? campos.marca.valor : ''),
          baseNum: numeroBase(campos.base ? campos.base.valor : ''),
          norm: normalizar(textoBusqueda),
        });
        infoHoja.cuenta++;
      }
    }
    return { registros, referencias, hojas };
  }

  /* ---------- Búsqueda ---------- */

  const ALIAS = {};
  for (const [k, def] of Object.entries(CAMPOS)) for (const a of def.alias) ALIAS[a] = k;
  ALIAS.hoja = '@hoja'; ALIAS.estado = '@estado'; ALIAS.ano = '@anio'; ALIAS.anio = '@anio';

  /** "marca:dunkin \"km 40\" 112" -> [{campo:'marca', texto:'DUNKIN'}, {texto:'KM 40'}, {texto:'112'}] */
  function interpretar(consulta) {
    const partes = [];
    const re = /(?:([a-zA-ZñÑáéíóú]+):)?(?:"([^"]*)"|(\S+))/g;
    let m;
    while ((m = re.exec(consulta))) {
      const clave = m[1] ? normalizar(m[1]).toLowerCase() : null;
      const texto = normalizar(m[2] ?? m[3] ?? '');
      if (!texto) continue;
      if (clave && ALIAS[clave]) partes.push({ campo: ALIAS[clave], texto });
      else partes.push({ texto: clave && !ALIAS[clave] ? normalizar(m[0].replace(/"/g, '')) : texto });
    }
    return partes;
  }

  /*
   * Coincidencia "completa", no como trozo suelto:
   *  - números: no pueden estar pegados a otros dígitos (225 no encuentra 1225 ni 2250,
   *    pero sí 10.86.225.0 o ADMTIENDA225). Con punto (10.8, 10.90) vale como inicio de una IP.
   *  - texto: debe coincidir al inicio de una palabra (punta -> Puntamar, no "Ex-punta").
   */
  const cacheRe = new Map();
  function patron(texto) {
    if (cacheRe.has(texto)) return cacheRe.get(texto);
    const escapado = texto.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    let fuente;
    if (/^\d+$/.test(texto)) fuente = '(?<![0-9])' + escapado + '(?![0-9])';
    else if (/^[\d.]+$/.test(texto)) fuente = '(?<![0-9.])' + escapado; // IP parcial: vale como inicio
    else fuente = '(?<![A-Z0-9])' + escapado;
    const re = new RegExp(fuente);
    cacheRe.set(texto, re);
    return re;
  }
  const contiene = (norm, texto) => patron(texto).test(norm);

  function coincide(reg, parte) {
    if (!parte.campo) return contiene(reg.norm, parte.texto);
    if (parte.campo === '@hoja') return normalizar(reg.hoja).includes(parte.texto);
    if (parte.campo === '@estado') return normalizar(ESTADOS[reg.estado].titulo).includes(parte.texto);
    if (parte.campo === '@anio') return reg.anio === parte.texto;
    if (parte.campo === 'base') return reg.baseNum === numeroBase(parte.texto) || normalizar(reg.campos.base?.valor).includes(parte.texto);
    if (parte.campo === 'marca') return reg.marcaNorm.includes(marcaNormal(parte.texto));
    const d = reg.campos[parte.campo];
    return !!d && contiene(normalizar(d.valor), parte.texto);
  }

  function filtrar(registros, partes) {
    if (!partes.length) return registros;
    return registros.filter((r) => partes.every((p) => coincide(r, p)));
  }

  window.Indice = { construir, interpretar, filtrar, normalizar, contiene, patron, marcaNormal, CAMPOS, VISTAS, FICHA_SERVIDOR, ESTADOS };
})();
