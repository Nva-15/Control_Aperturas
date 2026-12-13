/*
 * Lector de archivos .xlsx sin dependencias.
 * Un .xlsx es un ZIP con XML dentro: se descomprime con DecompressionStream
 * (Edge/Chrome) y se leen las hojas con DOMParser. Incluye hojas ocultas.
 *
 * LectorXlsx.leer(arrayBuffer) -> Promise<{ hojas: [{ nombre, oculta, filas }] }>
 *   filas: Map<númeroFila, Map<letraColumna, texto>>
 */
(function () {
  'use strict';

  const decodificador = new TextDecoder('utf-8');

  /** Índice del ZIP a partir del directorio central. */
  function indiceZip(buffer) {
    const vista = new DataView(buffer);
    const bytes = new Uint8Array(buffer);
    let fin = -1;
    for (let i = buffer.byteLength - 22; i >= Math.max(0, buffer.byteLength - 65557); i--) {
      if (vista.getUint32(i, true) === 0x06054b50) { fin = i; break; }
    }
    if (fin < 0) throw new Error('El archivo no es un Excel válido (.xlsx).');

    const total = vista.getUint16(fin + 10, true);
    let pos = vista.getUint32(fin + 16, true);
    const entradas = new Map();
    for (let k = 0; k < total; k++) {
      if (vista.getUint32(pos, true) !== 0x02014b50) break;
      const metodo = vista.getUint16(pos + 10, true);
      const tamComprimido = vista.getUint32(pos + 20, true);
      const largoNombre = vista.getUint16(pos + 28, true);
      const largoExtra = vista.getUint16(pos + 30, true);
      const largoComentario = vista.getUint16(pos + 32, true);
      const inicioLocal = vista.getUint32(pos + 42, true);
      const nombre = decodificador.decode(bytes.subarray(pos + 46, pos + 46 + largoNombre));
      entradas.set(nombre, { metodo, tamComprimido, inicioLocal });
      pos += 46 + largoNombre + largoExtra + largoComentario;
    }

    async function texto(nombre) {
      const e = entradas.get(nombre);
      if (!e) return null;
      const nLocal = vista.getUint16(e.inicioLocal + 26, true);
      const xLocal = vista.getUint16(e.inicioLocal + 28, true);
      const inicio = e.inicioLocal + 30 + nLocal + xLocal;
      const datos = bytes.subarray(inicio, inicio + e.tamComprimido);
      if (e.metodo === 0) return decodificador.decode(datos);
      if (e.metodo !== 8) throw new Error('Compresión no soportada en ' + nombre);
      const flujo = new Blob([datos]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      return await new Response(flujo).text();
    }

    return { texto, tiene: (n) => entradas.has(n) };
  }

  const xml = (t) => new DOMParser().parseFromString(t, 'application/xml');

  /** Texto de un <si> o <is>, sin las guías fonéticas (<rPh>). */
  function textoRico(nodo) {
    let s = '';
    const ts = nodo.getElementsByTagName('t');
    for (let i = 0; i < ts.length; i++) {
      if (ts[i].parentNode && ts[i].parentNode.nodeName === 'rPh') continue;
      s += ts[i].textContent;
    }
    return s;
  }

  function rutaHoja(destino) {
    if (destino.startsWith('/')) return destino.slice(1);
    return 'xl/' + destino.replace(/^\.\//, '');
  }

  async function leer(buffer) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('Este navegador no puede leer Excel. Usa Microsoft Edge o Google Chrome actualizados.');
    }
    const zip = indiceZip(buffer);

    const libroTxt = await zip.texto('xl/workbook.xml');
    if (!libroTxt) throw new Error('No se encontró el libro dentro del archivo.');
    const libro = xml(libroTxt);
    const rels = xml(await zip.texto('xl/_rels/workbook.xml.rels'));

    const destinos = new Map();
    for (const r of rels.getElementsByTagName('Relationship')) {
      destinos.set(r.getAttribute('Id'), r.getAttribute('Target'));
    }

    const compartidos = [];
    const ssTxt = await zip.texto('xl/sharedStrings.xml');
    if (ssTxt) {
      for (const si of xml(ssTxt).getElementsByTagName('si')) compartidos.push(textoRico(si));
    }

    const hojas = [];
    for (const h of libro.getElementsByTagName('sheet')) {
      const nombre = h.getAttribute('name');
      const estado = h.getAttribute('state');
      const rid = h.getAttribute('r:id') || h.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const destino = destinos.get(rid);
      if (!destino) continue;
      const ruta = rutaHoja(destino);
      const contenido = await zip.texto(ruta);
      if (!contenido) continue; // hojas de gráfico u otros tipos

      const filas = new Map();
      for (const c of xml(contenido).getElementsByTagName('c')) {
        const ref = c.getAttribute('r');
        if (!ref) continue;
        const m = /^([A-Z]+)(\d+)$/.exec(ref);
        if (!m) continue;
        const tipo = c.getAttribute('t');
        let valor = null;
        if (tipo === 'inlineStr') {
          const is = c.getElementsByTagName('is')[0];
          valor = is ? textoRico(is) : null;
        } else {
          const v = c.getElementsByTagName('v')[0];
          if (v) {
            valor = v.textContent;
            if (tipo === 's') valor = compartidos[+valor] ?? '';
            else if (tipo === 'b') valor = valor === '1' ? 'VERDADERO' : 'FALSO';
          }
        }
        if (valor === null) continue;
        valor = String(valor).trim();
        if (valor === '') continue;
        const fila = +m[2];
        if (!filas.has(fila)) filas.set(fila, new Map());
        filas.get(fila).set(m[1], valor);
      }
      hojas.push({ nombre, oculta: estado === 'hidden' || estado === 'veryHidden', filas });
    }
    return { hojas };
  }

  /** "A" -> 0, "Z" -> 25, "AA" -> 26 */
  function indiceColumna(letras) {
    let n = 0;
    for (const ch of letras) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }

  window.LectorXlsx = { leer, indiceColumna };
})();
