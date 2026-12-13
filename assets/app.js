/*
 * Buscador de Aperturas · interfaz.
 * El Excel se vincula una vez (File System Access API) y se vuelve a leer
 * cada vez que se abre la página o cambia el archivo sincronizado por OneDrive.
 */
(function () {
  'use strict';

  const { construir, interpretar, filtrar, normalizar, CAMPOS, VISTAS, FICHA_SERVIDOR, ESTADOS } = window.Indice;
  const $ = (id) => document.getElementById(id);

  const estado = {
    indice: null,
    manejador: null,          // FileSystemFileHandle del Excel vinculado
    fuente: null,             // 'sharepoint' | 'local'
    soloBase: true,           // un número solo muestra primero/solo las tiendas con esa base
    modoBase: null,
    ultimaModificacion: 0,
    leyendo: false,
    vista: VISTAS[0].id,
    consulta: '',
    partes: [],
    filtros: { estado: null, marca: null, hoja: null }, // Set de valores activos (null = aún sin datos)
    orden: { campo: null, asc: true },
    limite: 200,
    resultados: [],
    seleccionado: null,
  };

  /* ============================================================
     Utilidades
     ============================================================ */

  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  const VOCALES = { A: 'aáàäâ', E: 'eéèëê', I: 'iíìïî', O: 'oóòöô', U: 'uúùüû', N: 'nñ' };
  function patronFlexible(t) {
    return [...t].map((ch) => {
      const u = ch.toUpperCase();
      if (VOCALES[u]) return '[' + VOCALES[u] + VOCALES[u].toUpperCase() + ']';
      return ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }).join('');
  }
  let reResaltar = null;
  function prepararResaltado() {
    const textos = estado.partes.map((p) => p.texto).filter((t) => t.length > 0);
    // Mismas reglas que la búsqueda: números completos y texto al inicio de palabra
    const conLimites = (t) => {
      const p = patronFlexible(t);
      if (/^\d+$/.test(t)) return '(?<![0-9])' + p + '(?![0-9])';
      if (/^[\d.]+$/.test(t)) return '(?<![0-9.])' + p;
      return '(?<![A-Za-z0-9À-ÿ])' + p;
    };
    reResaltar = textos.length ? new RegExp('(' + textos.map(conLimites).join('|') + ')', 'gi') : null;
  }
  function resaltar(texto) {
    const e = esc(texto);
    if (!reResaltar) return e;
    // Resalta solo fuera de las entidades HTML ya escapadas
    return e.split(/(&[a-z#0-9]+;)/i).map((trozo) => (trozo.startsWith('&') && trozo.endsWith(';') ? trozo : trozo.replace(reResaltar, '<mark>$1</mark>'))).join('');
  }

  function aviso(texto, icono = 'bi-check2-circle') {
    const el = document.createElement('div');
    el.className = 'aviso';
    el.innerHTML = `<i class="bi ${icono}"></i><span>${esc(texto)}</span>`;
    $('avisos').appendChild(el);
    setTimeout(() => el.remove(), 3200);
  }

  async function copiar(texto) {
    try {
      await navigator.clipboard.writeText(texto);
    } catch {
      const t = document.createElement('textarea');
      t.value = texto; t.style.position = 'fixed'; t.style.opacity = '0';
      document.body.appendChild(t); t.select(); document.execCommand('copy'); t.remove();
    }
  }

  function fechaHora(ms) {
    const d = new Date(ms);
    return d.toLocaleDateString('es-PE', { day: '2-digit', month: '2-digit', year: 'numeric' }) + ' ' +
      d.toLocaleTimeString('es-PE', { hour: '2-digit', minute: '2-digit' });
  }

  function diasHasta(fecha) {
    const hoy = new Date(); hoy.setHours(0, 0, 0, 0);
    const f = new Date(fecha.getUTCFullYear(), fecha.getUTCMonth(), fecha.getUTCDate());
    return Math.round((f - hoy) / 86400000);
  }

  const esPendiente = (v) => /^(PEND\.?|N\/A|N\/R|-|NINGUNO|#VALUE!|#N\/A|#REF!)$/i.test(String(v).trim());

  /* ============================================================
     Archivo vinculado (IndexedDB guarda el "manejador" del archivo)
     ============================================================ */

  function abrirDB() {
    return new Promise((ok, mal) => {
      const r = indexedDB.open('buscador-aperturas', 1);
      r.onupgradeneeded = () => r.result.createObjectStore('archivo');
      r.onsuccess = () => ok(r.result);
      r.onerror = () => mal(r.error);
    });
  }
  async function guardarManejador(m) {
    const db = await abrirDB();
    await new Promise((ok, mal) => { const tx = db.transaction('archivo', 'readwrite'); tx.objectStore('archivo').put(m, 'excel'); tx.oncomplete = ok; tx.onerror = () => mal(tx.error); });
  }
  async function leerManejador() {
    const db = await abrirDB();
    return new Promise((ok) => { const r = db.transaction('archivo').objectStore('archivo').get('excel'); r.onsuccess = () => ok(r.result || null); r.onerror = () => ok(null); });
  }

  /* ============================================================
     SharePoint: el favorito «Enviar al buscador» descarga el Excel con la
     sesión del usuario (solo lectura) y lo envía a esta página por postMessage.
     ============================================================ */

  const esWeb = location.protocol === 'https:' || location.protocol === 'http:';
  const urlBuscador = location.origin + location.pathname;
  const RE_ORIGEN_SP = /^https:\/\/[a-z0-9-]+(-my)?\.sharepoint\.com$/i;

  const leerAjuste = (k, def = '') => { try { return localStorage.getItem(k) ?? def; } catch { return def; } };
  const guardarAjuste = (k, v) => { try { localStorage.setItem(k, v); } catch {} };

  function enlaceValido(u) {
    try { const x = new URL(u); return x.protocol === 'https:' && /\.sharepoint\.com$/i.test(x.hostname); } catch { return false; }
  }
  // Enlace del Excel «CONTROL APERTURAS TI» (solo abre para cuentas de NGR con acceso). Se puede cambiar en «Enlace».
  const ENLACE_PREDETERMINADO = 'https://bembos.sharepoint.com/:x:/s/AperturasSistemas/cQrZPmYkIQbES61UY0P5xdI7EgUDbZcw4jH_Oo0ayoA5pFPBMA';
  const enlaceSp = () => leerAjuste('buscador-enlace-sp') || ENLACE_PREDETERMINADO;

  async function guardarCache(buffer, nombre, modificado, recibido) {
    if (leerAjuste('buscador-cache', '1') !== '1') return;
    try {
      const db = await abrirDB();
      const tx = db.transaction('archivo', 'readwrite');
      tx.objectStore('archivo').put({ buffer, nombre, modificado, recibido }, 'ultimo');
    } catch { /* sin IndexedDB: los datos solo duran mientras la página esté abierta */ }
  }
  async function leerCache() {
    try {
      const db = await abrirDB();
      return await new Promise((ok) => { const r = db.transaction('archivo').objectStore('archivo').get('ultimo'); r.onsuccess = () => ok(r.result || null); r.onerror = () => ok(null); });
    } catch { return null; }
  }
  async function borrarCache() {
    try { const db = await abrirDB(); db.transaction('archivo', 'readwrite').objectStore('archivo').delete('ultimo'); } catch {}
  }

  /*
   * Código del favorito. Se ejecuta en la pestaña de SharePoint, por eso no usa nada
   * de este archivo: recibe la dirección del buscador (B) y el enlace del Excel (L).
   */
  async function favoritoEnviar(B, L) {
    var ORIGEN = new URL(B).origin;
    function aviso(t, error) {
      var d = document.getElementById('__buscadorAperturas');
      if (!d) {
        d = document.createElement('div');
        d.id = '__buscadorAperturas';
        d.style.cssText = 'position:fixed;z-index:2147483647;right:20px;bottom:20px;max-width:380px;padding:12px 16px;border-radius:10px;font:14px "Segoe UI",sans-serif;color:#fff;box-shadow:0 8px 24px rgba(0,0,0,.35)';
        document.body.appendChild(d);
      }
      d.style.background = error ? '#b91c1c' : '#9b1437';
      d.textContent = t;
    }
    if (!/\.sharepoint\.com$/i.test(location.hostname)) {
      if (confirm('«Enviar al buscador» funciona en una pestaña de SharePoint. ¿Abrir ahora el Excel de aperturas?')) location.href = L;
      return;
    }
    // Sin buscador que la haya abierto, se abre uno ya (dentro del clic, para que no lo bloqueen)
    var destino = null;
    try { destino = window.opener && !window.opener.closed ? window.opener : null; } catch (e) { destino = null; }
    var nueva = destino ? null : window.open(B + '#sharepoint', '_blank');

    function entregar(w, msg, segundos) {
      return new Promise(function (ok) {
        var listo = false, fin = Date.now() + segundos * 1000;
        function oir(e) {
          if (e.origin !== ORIGEN || !e.data) return;
          if (e.data.tipo === 'buscador-listo' && !listo) { listo = true; w.postMessage(msg, ORIGEN); }
          if (e.data.tipo === 'excel-recibido') { removeEventListener('message', oir); clearInterval(t); ok(true); }
        }
        addEventListener('message', oir);
        var t = setInterval(function () {
          if (Date.now() > fin || !w || w.closed) { clearInterval(t); removeEventListener('message', oir); ok(false); return; }
          if (!listo) { try { w.postMessage({ tipo: 'ping' }, ORIGEN); } catch (e) {} }
        }, 250);
      });
    }

    try {
      aviso('Leyendo el Excel de SharePoint…');
      var x = new URL(L), sd = x.searchParams.get('sourcedoc'), D;
      if (sd) D = x.origin + x.pathname.split('/_layouts/')[0] + '/_layouts/15/download.aspx?UniqueId=' + encodeURIComponent(sd.replace(/[{}]/g, ''));
      else { x.searchParams.set('download', '1'); D = x.href; }
      var r = await fetch(D, { credentials: 'include' });
      if (!r.ok) throw new Error('SharePoint respondió ' + r.status + '. ¿Tienes acceso al archivo?');
      var buffer = await r.arrayBuffer();
      var firma = new Uint8Array(buffer, 0, 2);
      if (firma[0] !== 0x50 || firma[1] !== 0x4b) throw new Error('SharePoint no devolvió el Excel. Recarga la página por si la sesión venció.');
      var cd = r.headers.get('content-disposition') || '';
      var m = /filename\*=UTF-8''([^;]+)/i.exec(cd) || /filename="?([^";]+)"?/i.exec(cd);
      var msg = {
        tipo: 'excel-aperturas', buffer: buffer,
        nombre: m ? decodeURIComponent(m[1]) : 'CONTROL APERTURAS TI.xlsx',
        modificado: Date.parse(r.headers.get('last-modified') || '') || Date.now(),
      };
      var ok = destino ? await entregar(destino, msg, 2) : false;
      if (!ok) {
        if (!nueva) nueva = window.open(B + '#sharepoint', '_blank');
        if (!nueva) throw new Error('El navegador bloqueó la ventana del buscador. Permite ventanas emergentes para este sitio y vuelve a pulsar el favorito.');
        ok = await entregar(nueva, msg, 20);
      }
      if (!ok) throw new Error('El buscador no respondió. Ábrelo en ' + B + ' y vuelve a pulsar el favorito.');
      aviso('✓ Datos enviados al buscador. Ya puedes cerrar esta pestaña.');
      if (destino) { try { destino.focus(); } catch (e) {} setTimeout(function () { window.close(); }, 1200); }
    } catch (e) {
      aviso('No se pudo enviar al buscador: ' + (e.message || e), true);
    }
  }

  function codigoFavorito(enlace) {
    const codigo = '(' + favoritoEnviar.toString() + ')(' + JSON.stringify(urlBuscador) + ',' + JSON.stringify(enlace) + ');void 0';
    return 'javascript:' + encodeURIComponent(codigo.replace(/\n\s*/g, '\n'));
  }

  function actualizarBotonesSp() {
    const hay = enlaceValido(enlaceSp());
    $('btnActualizarSp').hidden = !hay || msVinculado();
    $('btnActualizarSp2').hidden = !hay;
  }

  function prepararDialogoSp() {
    const enlace = enlaceSp();
    $('enlaceSp').value = enlace;
    $('enlaceSpError').hidden = true;
    $('avisoLocal').hidden = esWeb;
    $('guardarCache').checked = leerAjuste('buscador-cache', '1') === '1';
    refrescarFavorito();
  }
  function refrescarFavorito() {
    const enlace = $('enlaceSp').value.trim();
    const valido = enlaceValido(enlace) && esWeb;
    const m = $('marcador');
    m.href = valido ? codigoFavorito(enlace) : '#';
    m.style.opacity = valido ? '1' : '.45';
    m.style.pointerEvents = valido ? '' : 'none';
    $('btnCopiarMarcador').disabled = !valido;
  }

  function abrirSharePoint() {
    const enlace = enlaceSp();
    if (!enlaceValido(enlace)) { prepararDialogoSp(); $('dialogoSp').showModal(); return; }
    if (!esWeb) { prepararDialogoSp(); $('dialogoSp').showModal(); return; }
    window.open(enlace, '_blank');
    aviso('En la pestaña del Excel, pulsa el favorito «Enviar al buscador»', 'bi-send');
  }

  // Recepción de los datos que envía el favorito desde SharePoint
  window.addEventListener('message', (e) => {
    if (!RE_ORIGEN_SP.test(e.origin) || !e.data || !e.source) return;
    if (e.data.tipo === 'ping') { e.source.postMessage({ tipo: 'buscador-listo' }, e.origin); return; }
    if (e.data.tipo === 'excel-aperturas' && e.data.buffer instanceof ArrayBuffer) {
      e.source.postMessage({ tipo: 'excel-recibido' }, e.origin);
      const archivo = new File([e.data.buffer], String(e.data.nombre || 'CONTROL APERTURAS TI.xlsx'), { lastModified: +e.data.modificado || Date.now() });
      procesarArchivo(archivo, false, 'sharepoint').then(() => {
        if (estado.indice) aviso('Datos recibidos de SharePoint', 'bi-cloud-check');
        if (location.hash === '#sharepoint') history.replaceState(null, '', location.pathname + location.search);
      });
      try { window.focus(); } catch {}
    }
  });

  /* ============================================================
     Microsoft 365 (Graph): inicio de sesión y carga automática
     La página se registró en Entra ID como "Buscador de Aperturas TI"
     (aplicación de página única, solo lectura: Files.Read.All delegado).
     Usa OAuth 2.0 con PKCE, sin secretos. El Excel se descarga por su
     enlace compartido (/shares/{id}/driveItem), así que basta con tener
     acceso al archivo aunque no a su carpeta.
     ============================================================ */

  const MS = {
    cliente: '9d9ac002-869b-4844-98c4-6ef9d156de19',
    inquilino: 'bd428504-cfda-4c19-926d-dba7aca5207f',
    redireccion: 'https://nva-15.github.io/Control_Aperturas/',
    alcance: 'openid profile offline_access https://graph.microsoft.com/Files.Read.All',
  };
  const msAutoridad = `https://login.microsoftonline.com/${MS.inquilino}/oauth2/v2.0`;
  const msDisponible = urlBuscador.replace(/index\.html$/i, '') === MS.redireccion;

  const b64url = (bytes) => {
    let s = ''; for (const b of new Uint8Array(bytes)) s += String.fromCharCode(b);
    return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  };
  const aleatorio = (n) => b64url(crypto.getRandomValues(new Uint8Array(n)));

  const leerSesionMs = () => { try { return JSON.parse(localStorage.getItem('buscador-ms') || 'null'); } catch { return null; } };
  const guardarSesionMs = (s) => { try { if (s) localStorage.setItem('buscador-ms', JSON.stringify(s)); else localStorage.removeItem('buscador-ms'); } catch {} };
  const msVinculado = () => !!leerSesionMs();

  async function urlAutorizacionMs(silencioso) {
    const verificador = aleatorio(48);
    const reto = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verificador)));
    const st = aleatorio(16);
    const p = new URLSearchParams({
      client_id: MS.cliente, response_type: 'code', response_mode: 'query', redirect_uri: MS.redireccion,
      scope: MS.alcance, state: st, code_challenge: reto, code_challenge_method: 'S256',
    });
    const s = leerSesionMs();
    if (s && s.usuario) p.set('login_hint', s.usuario);
    if (silencioso) p.set('prompt', 'none');
    return { url: `${msAutoridad}/authorize?${p}`, verificador, st };
  }

  async function iniciarSesionMs(silencioso = false) {
    if (!msDisponible) {
      aviso('El inicio de sesión con Microsoft funciona desde https://nva-15.github.io/Control_Aperturas/', 'bi-exclamation-triangle');
      return;
    }
    const { url, verificador, st } = await urlAutorizacionMs(silencioso);
    sessionStorage.setItem('buscador-ms-pkce', JSON.stringify({ verificador, st, silencioso }));
    location.assign(url);
  }

  /*
   * Comprueba en segundo plano (marco oculto, sin pantallas) si ya se puede usar
   * Microsoft 365: si TI aprobó la aplicación y hay sesión de Microsoft en el navegador,
   * se conecta sola. Si no, no muestra nada y se sigue con el favorito.
   * Como mucho una vez cada 4 horas.
   */
  async function comprobarMsEnSegundoPlano() {
    if (!msDisponible || msVinculado()) return false;
    if (Date.now() - +leerAjuste('buscador-ms-comprobado', '0') < 4 * 3600e3) return false;
    guardarAjuste('buscador-ms-comprobado', String(Date.now()));
    const { url, verificador, st } = await urlAutorizacionMs(true);
    const marco = document.createElement('iframe');
    marco.hidden = true;
    marco.title = 'Comprobación de Microsoft 365';
    marco.src = url;
    document.body.append(marco);
    const resp = await new Promise((resolver) => {
      const inicio = Date.now();
      const t = setInterval(() => {
        let q = '';
        try { if (marco.contentWindow.location.origin === location.origin) q = marco.contentWindow.location.search; } catch { /* aún en Microsoft */ }
        if (/[?&](code|error)=/.test(q)) { clearInterval(t); resolver(new URLSearchParams(q)); }
        else if (Date.now() - inicio > 15000) { clearInterval(t); resolver(null); }
      }, 250);
    });
    marco.remove();
    if (!resp || resp.get('state') !== st || !resp.get('code')) return false;
    try {
      await pedirTokenMs({ grant_type: 'authorization_code', code: resp.get('code'), redirect_uri: MS.redireccion, code_verifier: verificador });
      return true;
    } catch { return false; }
  }

  async function pedirTokenMs(campos) {
    const r = await fetch(`${msAutoridad}/token`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({ client_id: MS.cliente, scope: MS.alcance, ...campos }),
    });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) { const e = new Error(j.error_description || j.error || 'HTTP ' + r.status); e.codigo = j.error; throw e; }
    const previa = leerSesionMs() || {};
    const s = { acceso: j.access_token, vence: Date.now() + ((j.expires_in || 3600) - 120) * 1000, renovar: j.refresh_token || previa.renovar, usuario: previa.usuario, nombre: previa.nombre };
    if (j.id_token) {
      try {
        const c = JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(j.id_token.split('.')[1].replace(/-/g, '+').replace(/_/g, '/')), (ch) => ch.charCodeAt(0))));
        s.usuario = c.preferred_username || s.usuario; s.nombre = c.name || s.nombre;
      } catch { /* sin datos del usuario */ }
    }
    guardarSesionMs(s);
    return s.acceso;
  }

  // Devuelve un token válido renovándolo si hace falta; null si hay que volver a iniciar sesión
  async function tokenMs() {
    const s = leerSesionMs();
    if (!s) return null;
    if (s.acceso && s.vence > Date.now()) return s.acceso;
    if (!s.renovar) return null;
    try {
      return await pedirTokenMs({ grant_type: 'refresh_token', refresh_token: s.renovar });
    } catch (e) {
      if (/invalid_grant|interaction_required|login_required/.test(e.codigo || '')) {
        guardarSesionMs({ usuario: s.usuario, nombre: s.nombre }); // sigue vinculado: se renueva con un redireccionamiento
        return null;
      }
      throw e;
    }
  }

  // Al volver de la página de Microsoft (?code=…&state=…)
  async function completarInicioMs() {
    const p = new URLSearchParams(location.search);
    if (!p.has('code') && !p.has('error')) return false;
    let guardado = null;
    try { guardado = JSON.parse(sessionStorage.getItem('buscador-ms-pkce') || 'null'); } catch {}
    sessionStorage.removeItem('buscador-ms-pkce');
    history.replaceState(null, '', location.pathname + location.hash);
    if (!guardado || p.get('state') !== guardado.st) return false;
    if (p.has('error')) {
      const err = p.get('error');
      const detalle = p.get('error_description') || err;
      if (!(guardado.silencioso && /login_required|interaction_required|consent_required/.test(err))) {
        mostrarError(/consent|access_denied|AADSTS65|AADSTS90094/i.test(err + ' ' + detalle)
          ? 'Falta la aprobación de un administrador de Microsoft 365 para la aplicación «Buscador de Aperturas TI» (permiso de solo lectura Files.Read.All). Mientras tanto puedes usar el favorito «Enviar al buscador».'
          : 'Microsoft no permitió el acceso: ' + detalle.split(/\r?\n/)[0]);
      }
      return false;
    }
    try {
      await pedirTokenMs({ grant_type: 'authorization_code', code: p.get('code'), redirect_uri: MS.redireccion, code_verifier: guardado.verificador });
      return true;
    } catch (e) {
      mostrarError('No se pudo completar el inicio de sesión con Microsoft: ' + e.message);
      return false;
    }
  }

  async function errorGraph(r) {
    const j = await r.json().catch(() => ({}));
    const m = (j.error && j.error.message) || 'HTTP ' + r.status;
    if (r.status === 403) return 'Tu cuenta no tiene acceso a ese Excel (' + m + ').';
    if (r.status === 404) return 'No se encontró el Excel con ese enlace. Revisa el enlace en «SharePoint».';
    return m;
  }

  let msEtag = null;
  let msOcupado = false;
  async function cargarDesdeMicrosoft(silencioso) {
    if (msOcupado || estado.leyendo) return;
    const enlace = enlaceSp();
    if (!enlaceValido(enlace)) {
      if (!silencioso) { prepararDialogoSp(); $('dialogoSp').showModal(); $('enlaceSp').focus(); aviso('Pega primero el enlace del Excel', 'bi-link-45deg'); }
      return;
    }
    msOcupado = true;
    try {
      const token = await tokenMs();
      if (!token) {
        if (!silencioso) await iniciarSesionMs(false);
        else actualizarBotonesMs();
        return;
      }
      const h = { Authorization: 'Bearer ' + token };
      const base = `https://graph.microsoft.com/v1.0/shares/u!${b64url(new TextEncoder().encode(enlace))}/driveItem`;
      const rm = await fetch(base, { headers: h });
      if (!rm.ok) throw new Error(await errorGraph(rm));
      const meta = await rm.json();
      if (estado.indice && estado.fuente === 'microsoft' && meta.eTag && meta.eTag === msEtag) {
        estado.revisadoMs = Date.now();
        pintarMetaMs();
        return; // sin cambios
      }
      if (!silencioso && !estado.indice) { mostrar('cargando'); $('textoCargando').textContent = 'Descargando el Excel desde Microsoft 365…'; }
      const url = meta['@microsoft.graph.downloadUrl'];
      const rd = url ? await fetch(url) : await fetch(base + '/content', { headers: h });
      if (!rd.ok) throw new Error(await errorGraph(rd));
      const buffer = await rd.arrayBuffer();
      const habiaDatos = estado.fuente === 'microsoft' && !!msEtag;
      msEtag = meta.eTag;
      estado.revisadoMs = Date.now();
      await procesarArchivo(new File([buffer], meta.name || 'CONTROL APERTURAS TI.xlsx', { lastModified: Date.parse(meta.lastModifiedDateTime) || Date.now() }), !!estado.indice, 'microsoft');
      if (habiaDatos) aviso('El Excel cambió en SharePoint: datos actualizados', 'bi-cloud-check');
    } catch (e) {
      if (!silencioso) mostrarError('No se pudo leer el Excel desde Microsoft 365: ' + e.message);
      else console.warn('Microsoft 365:', e);
    } finally {
      msOcupado = false;
    }
  }

  function pintarMetaMs() {
    if (estado.fuente !== 'microsoft' || !estado.indice) return;
    const hora = (ms) => new Date(ms).toLocaleTimeString('es-PE', { hour: '2-digit', minute: '2-digit' });
    $('archivoMeta').textContent = 'Microsoft 365 · modificado ' + fechaHora(estado.ultimaModificacion) + ' · revisado ' + hora(estado.revisadoMs || Date.now()) + ' (se actualiza solo)';
  }

  function actualizarBotonesMs() {
    const vinculado = msVinculado();
    const s = leerSesionMs();
    $('btnMs').innerHTML = vinculado ? '<i class="bi bi-arrow-clockwise"></i> Actualizar' : '<i class="bi bi-microsoft"></i> Microsoft 365';
    $('btnMs').title = vinculado ? 'Traer ahora la última versión del Excel' : 'Iniciar sesión con Microsoft 365';
    $('btnMs').hidden = !vinculado;                 // antes de la aprobación de TI se usa el favorito
    $('btnActualizarSp').hidden = vinculado;
    $('msCuenta').hidden = !vinculado;
    $('btnSalirMs').hidden = !vinculado;
    $('msUsuario').textContent = s && (s.nombre || s.usuario) ? (s.nombre || s.usuario) : 'tu cuenta';
  }

  function cerrarSesionMs() {
    guardarSesionMs(null);
    msEtag = null;
    actualizarBotonesMs();
    aviso('Se desconectó Microsoft 365 en este navegador', 'bi-box-arrow-right');
  }

  const soportaVinculo = 'showOpenFilePicker' in window;

  async function vincular() {
    if (!soportaVinculo) { $('entradaArchivo').click(); return; }
    try {
      const [m] = await window.showOpenFilePicker({
        id: 'excel-aperturas',
        types: [{ description: 'Excel', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx', '.xlsm'] } }],
        excludeAcceptAllOption: false,
        multiple: false,
      });
      await usarManejador(m, true);
    } catch (e) {
      if (e && e.name === 'AbortError') return;
      mostrarError('No se pudo vincular el archivo: ' + (e.message || e));
    }
  }

  async function usarManejador(m, guardar) {
    estado.manejador = m;
    if (guardar) { try { await guardarManejador(m); } catch { /* sin IndexedDB: funciona igual en esta sesión */ } }
    estado.ultimaModificacion = 0;
    await leerDesdeManejador(false);
  }

  async function pedirPermiso() {
    if (!estado.manejador) return vincular();
    try {
      const p = await estado.manejador.requestPermission({ mode: 'read' });
      if (p === 'granted') await leerDesdeManejador(false);
    } catch (e) { mostrarError('No se pudo abrir el archivo vinculado: ' + (e.message || e)); }
  }

  async function leerDesdeManejador(silencioso) {
    if (!estado.manejador || estado.leyendo) return;
    if (silencioso && estado.fuente !== 'local') return; // con datos de SharePoint no se relee el archivo local
    try {
      if ((await estado.manejador.queryPermission({ mode: 'read' })) !== 'granted') return;
      const archivo = await estado.manejador.getFile();
      if (silencioso && archivo.lastModified === estado.ultimaModificacion) return;
      await procesarArchivo(archivo, silencioso);
      if (silencioso) aviso('Excel actualizado desde OneDrive', 'bi-cloud-check');
    } catch (e) {
      if (silencioso) return; // se reintenta en la próxima revisión
      const msj = e && e.name === 'NotFoundError'
        ? 'No se encontró el Excel vinculado. ¿Se movió o renombró? Vuelve a vincularlo.'
        : e && e.name === 'NotReadableError'
          ? 'Windows no dejó leer el Excel (puede estar descargándose de OneDrive o bloqueado). Intenta recargar en unos segundos.'
          : 'No se pudo leer el Excel: ' + (e.message || e);
      mostrarError(msj);
    }
  }

  /**
   * origen: 'local' (archivo del equipo), 'sharepoint' (recibido del favorito)
   * o 'cache' (últimos datos guardados de SharePoint, con su fecha de recepción).
   */
  async function procesarArchivo(archivo, silencioso, origen = 'local', recibido = Date.now()) {
    estado.leyendo = true;
    if (!silencioso) mostrar('cargando');
    try {
      if (/\.(url|lnk)$/i.test(archivo.name) || !/\.xls[xm]$/i.test(archivo.name)) {
        throw new Error(`«${archivo.name}» es un acceso directo, no el Excel. Usa «Conectar con SharePoint» para leer el Excel directamente desde su enlace.`);
      }
      const buffer = await archivo.arrayBuffer();
      const libro = await window.LectorXlsx.leer(buffer);
      estado.indice = construir(libro);
      estado.ultimaModificacion = archivo.lastModified;
      estado.fuente = origen === 'local' ? 'local' : origen === 'microsoft' ? 'microsoft' : origen === 'cache' ? (leerAjuste('buscador-fuente') === 'microsoft' ? 'microsoft' : 'sharepoint') : 'sharepoint';
      try { localStorage.setItem('buscador-fuente', estado.fuente); } catch {}
      if (origen === 'sharepoint' || origen === 'microsoft') guardarCache(buffer, archivo.name, archivo.lastModified, recibido);

      const hora = (ms) => new Date(ms).toLocaleTimeString('es-PE', { hour: '2-digit', minute: '2-digit' });
      $('archivoNombre').textContent = archivo.name;
      $('archivoMeta').textContent =
        origen === 'local' ? 'Archivo del equipo · modificado ' + fechaHora(archivo.lastModified) + ' · leído ' + hora(Date.now())
        : origen === 'sharepoint' ? 'SharePoint · modificado ' + fechaHora(archivo.lastModified) + ' · recibido ' + hora(recibido)
        : origen === 'microsoft' ? ''
        : estado.fuente === 'microsoft' ? 'Últimos datos guardados (' + fechaHora(recibido) + '). Buscando cambios en Microsoft 365…'
        : 'Últimos datos de SharePoint, recibidos ' + fechaHora(recibido) + '. Pulsa «Actualizar desde SharePoint» para traer los cambios.';
      if (origen === 'microsoft') pintarMetaMs();
      $('btnRecargar').hidden = !(estado.fuente === 'local' && estado.manejador);
      actualizarBotonesSp();
      prepararFiltros();
      mostrar('datos');
      renderizar();
      if (estado.seleccionado !== null) {
        const r = estado.indice.registros.find((x) => x.hoja === estado.seleccionado.hoja && x.fila === estado.seleccionado.fila);
        if (r) abrirDetalle(r.id); else cerrarDetalle();
      }
    } catch (e) {
      mostrarError(e.message || String(e));
    } finally {
      estado.leyendo = false;
    }
  }

  function mostrar(que) {
    $('estadoInicial').hidden = que !== 'inicial';
    $('estadoCargando').hidden = que !== 'cargando';
    $('estadoDatos').hidden = que !== 'datos';
    $('filtros').hidden = que !== 'datos';
    $('btnExportar').hidden = que !== 'datos';
    if (que !== 'error') $('estadoError').hidden = true;
  }
  function mostrarError(texto) {
    if (!estado.indice) mostrar('inicial');
    $('estadoCargando').hidden = true;
    $('textoError').textContent = texto;
    $('estadoError').hidden = false;
  }

  /* ============================================================
     Filtros laterales
     ============================================================ */

  function prepararFiltros() {
    const { registros, referencias, hojas } = estado.indice;
    const cuenta = (lista, fn) => { const m = new Map(); for (const x of lista) { const k = fn(x); if (k) m.set(k, (m.get(k) || 0) + 1); } return m; };

    const porEstado = cuenta(registros, (r) => r.estado);
    const porMarca = cuenta(registros, (r) => r.marcaNorm);
    const conservar = (clave, valores) => {
      const previo = estado.filtros[clave];
      estado.filtros[clave] = previo ? new Set(valores.filter((v) => previo.has(v) || !previo.todos?.has(v))) : new Set(valores);
      estado.filtros[clave].todos = new Set(valores);
    };
    const estados = Object.keys(ESTADOS).filter((k) => porEstado.has(k));
    const marcas = [...porMarca.keys()].sort();
    const nombresHojas = hojas.map((h) => h.nombre);
    conservar('estado', estados);
    conservar('marca', marcas);
    conservar('hoja', nombresHojas);

    $('filtroEstado').innerHTML = estados.map((k) => opcionFiltro('estado', k, ESTADOS[k].titulo, porEstado.get(k), `<i class="bi ${ESTADOS[k].icono}"></i>`)).join('');
    $('filtroMarca').innerHTML = marcas.map((m) => opcionFiltro('marca', m, m, porMarca.get(m))).join('');
    const ordenHojas = [...hojas].sort((a, b) => (a.oculta - b.oculta) || (b.tienda - a.tienda));
    $('filtroHoja').innerHTML = ordenHojas.map((h) => opcionFiltro('hoja', h.nombre, h.nombre, h.cuenta,
      '', h.oculta ? '<i class="bi bi-eye-slash oculta" title="Hoja oculta en el Excel"></i>' : '')).join('');
    void referencias;
  }

  function opcionFiltro(grupo, valor, texto, cuenta, antes = '', despues = '') {
    const activo = estado.filtros[grupo].has(valor);
    return `<label class="filtro${cuenta ? '' : ' vacio'}">
      <input type="checkbox" data-grupo="${grupo}" value="${esc(valor)}"${activo ? ' checked' : ''}>
      ${antes}<span class="nombre" title="${esc(texto)}">${esc(texto)}</span>${despues}<span class="cuenta">${cuenta || 0}</span>
    </label>`;
  }

  /* ============================================================
     Resultados
     ============================================================ */

  function aplicar() {
    const { registros } = estado.indice;
    const f = estado.filtros;
    let lista = registros.filter((r) => f.estado.has(r.estado) && f.hoja.has(r.hoja) && (!r.marcaNorm || f.marca.has(r.marcaNorm)));
    lista = filtrar(lista, estado.partes);

    // Un número solo (ej. "225") se entiende como búsqueda de base; el resto queda a un clic
    estado.modoBase = null;
    const p0 = estado.partes[0];
    if (estado.partes.length === 1 && !p0.campo && /^\d+$/.test(p0.texto)) {
      const base = String(+p0.texto);
      const deBase = lista.filter((r) => r.baseNum === base);
      estado.modoBase = { base, nBase: deBase.length, nTodos: lista.length };
      if (estado.soloBase && deBase.length) lista = deBase;
      else lista = [...deBase, ...lista.filter((r) => r.baseNum !== base)];
    }

    const { campo, asc } = estado.orden;
    if (campo) {
      const valor = (r) => {
        if (campo === '@hoja') return r.hoja;
        const d = r.campos[campo];
        if (!d) return null;
        if (d.fecha) return d.fecha.getTime();
        if (d.numero !== undefined) return d.numero;
        const n = Number(d.valor);
        return isNaN(n) ? normalizar(d.valor) : n;
      };
      lista = [...lista].sort((a, b) => {
        const x = valor(a), y = valor(b);
        if (x === null && y === null) return 0;
        if (x === null) return 1;
        if (y === null) return -1;
        const c = typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y), 'es', { numeric: true });
        return asc ? c : -c;
      });
    }
    estado.resultados = lista;
  }

  function renderizar() {
    if (!estado.indice) return;
    aplicar();
    prepararResaltado();
    renderIndicadores();
    renderVistas();
    renderTabla();
    renderReferencias();
  }

  function renderIndicadores() {
    const { registros, hojas } = estado.indice;
    const ocultas = hojas.filter((h) => h.oculta).length;
    const enCurso = registros.filter((r) => r.estado === 'curso');
    const proximas = enCurso
      .filter((r) => r.campos.fecha && r.campos.fecha.fecha && diasHasta(r.campos.fecha.fecha) >= 0)
      .sort((a, b) => a.campos.fecha.fecha - b.campos.fecha.fecha);
    const prox = proximas[0];
    const proxTexto = prox ? (diasHasta(prox.campos.fecha.fecha) === 0 ? 'Hoy' : 'En ' + diasHasta(prox.campos.fecha.fecha) + ' d') : '—';
    const proxDetalle = prox ? esc((prox.campos.marca?.valor || '') + ' · ' + (prox.campos.local?.valor || '')) : 'Sin aperturas próximas';

    const tarjeta = (icono, fondo, color, valor, etiqueta, titulo = '') => `
      <div class="tarjeta indicador" title="${titulo}">
        <div class="icono" style="background:var(${fondo});color:var(${color})"><i class="bi ${icono}"></i></div>
        <div><div class="valor">${valor}</div><div class="etiqueta">${etiqueta}</div></div>
      </div>`;
    $('indicadores').innerHTML =
      tarjeta('bi-search', '--vino-50', '--vino-700', estado.resultados.length.toLocaleString('es-PE'), 'Resultados') +
      tarjeta('bi-shop', '--stone-100', '--stone-700', registros.length.toLocaleString('es-PE'), 'Tiendas en el archivo') +
      tarjeta('bi-layers', '--cielo-50', '--cielo-700', hojas.length, `Hojas · ${ocultas} ocultas`) +
      tarjeta('bi-hourglass-split', '--oro-50', '--oro-800', enCurso.length, 'Aperturas en curso') +
      tarjeta('bi-calendar-event', '--verde-50', '--verde-700', proxTexto, 'Próxima apertura', proxDetalle);
  }

  function renderVistas() {
    $('vistas').innerHTML = VISTAS.map((v) =>
      `<button type="button" role="tab" class="pestana${v.id === estado.vista ? ' activa' : ''}" data-vista="${v.id}" aria-selected="${v.id === estado.vista}">
        <i class="bi ${v.icono}"></i> ${esc(v.titulo)}</button>`).join('');
  }

  function camposVista() { return VISTAS.find((v) => v.id === estado.vista).campos; }

  function iconoOrden(campo) {
    if (estado.orden.campo !== campo) return '';
    return `<i class="bi bi-caret-${estado.orden.asc ? 'up' : 'down'}-fill"></i>`;
  }

  const MONO = new Set(['base', 'ip', 'vlan', 'aws', 'tsist', 'uint', 'storenum', 'sap', 'clog', 'cebe', 'sunat', 'serie', 'ubigeo', 'pixel', 'codint']);

  function celda(r, campo) {
    const d = r.campos[campo];
    if (!d) return '<td class="tenue">—</td>';
    let html = resaltar(d.valor);
    if (campo === 'local') return `<td class="local">${html}</td>`;
    if (campo === 'fecha' && d.fecha && r.estado === 'curso') {
      const n = diasHasta(d.fecha);
      const ins = n < 0 ? 'ins-gris' : n <= 7 ? 'ins-rojo' : n <= 30 ? 'ins-ambar' : 'ins-azul';
      html += ` <span class="insignia ${ins}">${n < 0 ? 'hace ' + -n + ' d' : n === 0 ? 'hoy' : 'en ' + n + ' d'}</span>`;
    }
    if (campo === 'avance' && d.numero !== undefined) {
      const ins = d.numero >= 0.95 ? 'ins-verde' : d.numero >= 0.7 ? 'ins-ambar' : 'ins-rojo';
      return `<td><span class="insignia ${ins}">${esc(d.valor)}</span></td>`;
    }
    const clase = (MONO.has(campo) ? 'mono ' : 'libre ') + (esPendiente(d.valor) ? 'tenue' : '');
    return `<td class="${clase}"><span class="celda-clip">${html}</span></td>`;
  }

  function renderAvisoBase() {
    const m = estado.modoBase;
    const caja = $('avisoBase');
    if (!m || !m.nBase || m.nTodos === m.nBase) { caja.hidden = true; return; }
    caja.hidden = false;
    caja.innerHTML = estado.soloBase
      ? `<i class="bi bi-funnel"></i><span>Mostrando las tiendas con <strong>base ${esc(m.base)}</strong> (${m.nBase}).</span>
         <button type="button" class="btn btn-sm btn-fantasma" data-solo-base="0">Ver también ${m.nTodos - m.nBase} ${m.nTodos - m.nBase === 1 ? 'coincidencia' : 'coincidencias'} en otros campos</button>`
      : `<i class="bi bi-search"></i><span>Mostrando todo lo que contiene <strong>${esc(m.base)}</strong> (${m.nTodos}); primero las de base ${esc(m.base)}.</span>
         <button type="button" class="btn btn-sm btn-fantasma" data-solo-base="1">Solo base ${esc(m.base)} (${m.nBase})</button>`;
  }

  function renderTabla() {
    renderAvisoBase();
    const campos = camposVista();
    $('tablaCabecera').innerHTML =
      `<th data-orden="@hoja">Hoja ${iconoOrden('@hoja')}</th>` +
      campos.map((c) => `<th data-orden="${c}">${esc(CAMPOS[c].titulo)} ${iconoOrden(c)}</th>`).join('');

    const lista = estado.resultados.slice(0, estado.limite);
    $('tablaCuerpo').innerHTML = lista.map((r) => {
      const e = ESTADOS[r.estado];
      const sel = estado.seleccionado && estado.seleccionado.hoja === r.hoja && estado.seleccionado.fila === r.fila;
      return `<tr data-id="${r.id}"${sel ? ' class="seleccionada"' : ''}>
        <td><span class="insignia ${e.insignia}" title="${esc(e.titulo)}">${r.oculta ? '<i class="bi bi-eye-slash"></i>' : `<i class="bi ${e.icono}"></i>`} ${esc(r.hoja)}</span></td>
        ${campos.map((c) => celda(r, c)).join('')}
      </tr>`;
    }).join('');

    $('sinResultados').hidden = estado.resultados.length > 0;
    const total = estado.resultados.length;
    $('pieTexto').textContent = total
      ? `Mostrando ${Math.min(total, estado.limite).toLocaleString('es-PE')} de ${total.toLocaleString('es-PE')} registros · clic en una fila para ver todos sus datos`
      : '';
    $('btnMas').hidden = total <= estado.limite;
  }

  function renderReferencias() {
    const libres = estado.partes.filter((p) => !p.campo);
    const soloBase = estado.modoBase && estado.modoBase.nBase && estado.soloBase;
    if (!libres.length || soloBase) { $('otrasHojas').hidden = true; return; }
    const encontradas = estado.indice.referencias.filter((x) => estado.filtros.hoja.has(x.hoja) && libres.every((p) => window.Indice.contiene(x.norm, p.texto)));
    $('otrasHojas').hidden = !encontradas.length;
    if (!encontradas.length) return;
    $('otrasCuenta').textContent = encontradas.length + ' filas';
    $('otrasCuerpo').innerHTML = encontradas.slice(0, 150).map((x) =>
      `<tr style="cursor:default"><td><span class="insignia ins-azul">${x.oculta ? '<i class="bi bi-eye-slash"></i> ' : ''}${esc(x.hoja)}</span></td>
       <td class="mono tenue">${x.fila}</td><td>${resaltar(x.texto)}</td></tr>`).join('');
  }

  /* ============================================================
     Panel de detalle
     ============================================================ */

  function abrirDetalle(id) {
    const r = estado.indice.registros[id];
    if (!r) return;
    estado.seleccionado = { hoja: r.hoja, fila: r.fila, id };
    const e = ESTADOS[r.estado];
    $('panelTitulo').textContent = [r.campos.marca?.valor, r.campos.local?.valor].filter(Boolean).join(' · ') || 'Registro';
    let ins = '';
    if (r.campos.base) ins += `<span class="insignia ins-vino mono">Base ${esc(r.campos.base.valor)}</span>`;
    ins += `<span class="insignia ${e.insignia}"><i class="bi ${e.icono}"></i> ${esc(e.titulo)}</span>`;
    ins += `<span class="insignia ins-gris">${r.oculta ? '<i class="bi bi-eye-slash"></i> ' : ''}${esc(r.hoja)} · fila ${r.fila}</span>`;
    if (r.campos.fecha) {
      let extra = '';
      if (r.campos.fecha.fecha && r.estado === 'curso') { const n = diasHasta(r.campos.fecha.fecha); extra = n < 0 ? ` (hace ${-n} d)` : n === 0 ? ' (hoy)' : ` (en ${n} d)`; }
      ins += `<span class="insignia ins-azul"><i class="bi bi-calendar-event"></i> ${esc(r.campos.fecha.valor)}${extra}</span>`;
    }
    $('panelInsignias').innerHTML = ins;
    $('panelFiltro').value = '';
    renderDetalle();
    $('panel').hidden = false;
    $('fondoPanel').hidden = false;
    document.querySelectorAll('#tablaCuerpo tr').forEach((tr) => tr.classList.toggle('seleccionada', +tr.dataset.id === id));
  }

  function cerrarDetalle() {
    $('panel').hidden = true;
    $('fondoPanel').hidden = true;
    estado.seleccionado = null;
    document.querySelectorAll('#tablaCuerpo tr.seleccionada').forEach((tr) => tr.classList.remove('seleccionada'));
  }

  function filaDato(titulo, valor, claveCopia) {
    const clase = esPendiente(valor) ? (/^PEND/i.test(valor) ? ' pend' : ' na') : '';
    return `<div class="dato">
      <div class="nombre">${esc(titulo)}</div>
      <div class="valor${clase}">${resaltar(valor)}</div>
      <button type="button" class="btn-icono" data-copiar="${esc(claveCopia)}" title="Copiar" aria-label="Copiar ${esc(titulo)}"><i class="bi bi-copy"></i></button>
    </div>`;
  }

  function renderDetalle() {
    const r = estado.indice.registros[estado.seleccionado.id];
    const filtro = normalizar($('panelFiltro').value);
    const ocultar = $('panelOcultarVacios').checked;
    const visible = (d) => (!ocultar || !esPendiente(d.valor)) && (!filtro || normalizar(d.titulo + ' ' + d.valor + ' ' + d.area).includes(filtro));

    let html = '';
    const ficha = FICHA_SERVIDOR.map((c) => r.campos[c]).filter((d) => d && visible(d));
    if (ficha.length) {
      html += `<section class="seccion destacada"><div class="seccion-titulo"><span><i class="bi bi-hdd-network"></i> Ficha de servidor</span></div>
        ${ficha.map((d) => filaDato(CAMPOS[d.campo].titulo, d.valor, d.col)).join('')}</section>`;
    }

    const grupos = new Map();
    for (const d of r.datos) {
      if (!visible(d)) continue;
      const area = d.area || 'Datos generales';
      if (!grupos.has(area)) grupos.set(area, []);
      grupos.get(area).push(d);
    }
    for (const [area, datos] of grupos) {
      html += `<section class="seccion"><div class="seccion-titulo"><span>${esc(area)}</span><span>${datos.length}</span></div>
        ${datos.map((d) => filaDato(d.titulo, d.valor, d.col)).join('')}</section>`;
    }

    // La misma base de la misma marca en otras hojas (historial, detenidas, conflictos)
    if (r.baseNum && r.marcaNorm) {
      const otras = estado.indice.registros.filter((x) => x.id !== r.id && x.baseNum === r.baseNum && x.marcaNorm === r.marcaNorm);
      if (otras.length) {
        html += `<section class="seccion"><div class="seccion-titulo"><span><i class="bi bi-diagram-2"></i> Misma base en otras hojas</span><span>${otras.length}</span></div>
          <div class="relacionadas">${otras.map((x) => {
            const e = ESTADOS[x.estado];
            return `<button type="button" class="relacionada" data-abrir="${x.id}">
              <span class="insignia ${e.insignia}">${esc(x.hoja)}</span>
              <span class="texto">${esc(x.campos.local?.valor || '')} <span class="tenue">· base ${esc(x.campos.base?.valor || '')}${x.campos.fecha ? ' · ' + esc(x.campos.fecha.valor) : ''}</span></span>
              <i class="bi bi-chevron-right"></i></button>`;
          }).join('')}</div></section>`;
      }
    }

    $('panelCuerpo').innerHTML = html || '<div class="vacio-estado"><i class="bi bi-funnel"></i><p>Ningún campo coincide con el filtro.</p></div>';
  }

  function textoFicha(r) {
    const lineas = [`${r.campos.marca?.valor || ''} - ${r.campos.local?.valor || ''}`.trim(), `Hoja: ${r.hoja} (fila ${r.fila})`, ''];
    for (const c of FICHA_SERVIDOR) {
      const d = r.campos[c];
      if (d) lineas.push(`${CAMPOS[c].titulo}: ${d.valor}`);
    }
    return lineas.join('\n');
  }

  /* ============================================================
     Exportar
     ============================================================ */

  function exportar() {
    const campos = camposVista();
    const csv = (v) => '"' + String(v ?? '').replace(/"/g, '""').replace(/\r?\n/g, ' ') + '"';
    const filas = [['Hoja', 'Estado', ...campos.map((c) => CAMPOS[c].titulo)].map(csv).join(';')];
    for (const r of estado.resultados) {
      filas.push([r.hoja, ESTADOS[r.estado].titulo, ...campos.map((c) => r.campos[c]?.valor ?? '')].map(csv).join(';'));
    }
    const blob = new Blob(['﻿' + filas.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `aperturas-${estado.vista}-${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }

  /* ============================================================
     Eventos
     ============================================================ */

  let espera = null;
  function cambiarConsulta(valor, inmediato) {
    estado.consulta = valor;
    estado.partes = interpretar(valor);
    estado.soloBase = true;
    estado.limite = 200;
    history.replaceState(null, '', valor ? '#q=' + encodeURIComponent(valor) : location.pathname + location.search);
    clearTimeout(espera);
    espera = setTimeout(renderizar, inmediato ? 0 : 120);
  }

  $('busqueda').addEventListener('input', (e) => cambiarConsulta(e.target.value));

  document.querySelector('.ayuda').addEventListener('click', (e) => {
    const b = e.target.closest('[data-ejemplo]');
    if (!b) return;
    $('busqueda').value = b.dataset.ejemplo;
    cambiarConsulta(b.dataset.ejemplo, true);
    $('busqueda').focus();
  });

  $('vistas').addEventListener('click', (e) => {
    const b = e.target.closest('[data-vista]');
    if (!b) return;
    estado.vista = b.dataset.vista;
    try { localStorage.setItem('buscador-vista', estado.vista); } catch {}
    renderVistas(); renderTabla();
  });

  $('tablaCabecera').addEventListener('click', (e) => {
    const th = e.target.closest('[data-orden]');
    if (!th) return;
    const c = th.dataset.orden;
    estado.orden = estado.orden.campo === c ? { campo: c, asc: !estado.orden.asc } : { campo: c, asc: true };
    aplicar(); renderTabla();
  });

  $('tablaCuerpo').addEventListener('click', (e) => {
    const tr = e.target.closest('tr[data-id]');
    if (tr) abrirDetalle(+tr.dataset.id);
  });

  $('btnMas').addEventListener('click', () => { estado.limite += 200; renderTabla(); });
  $('avisoBase').addEventListener('click', (e) => {
    const b = e.target.closest('[data-solo-base]');
    if (!b) return;
    estado.soloBase = b.dataset.soloBase === '1';
    estado.limite = 200;
    renderizar();
  });

  document.querySelector('.lateral').addEventListener('change', (e) => {
    const cb = e.target.closest('input[data-grupo]');
    if (!cb) return;
    const set = estado.filtros[cb.dataset.grupo];
    if (cb.checked) set.add(cb.value); else set.delete(cb.value);
    estado.limite = 200;
    renderizar();
  });
  document.querySelector('.lateral').addEventListener('click', (e) => {
    const b = e.target.closest('[data-todos]');
    if (!b || !estado.indice) return;
    const g = b.dataset.todos;
    const set = estado.filtros[g];
    const todos = set.todos;
    const marcarTodos = set.size < todos.size;
    const nuevo = new Set(marcarTodos ? todos : []);
    nuevo.todos = todos;
    estado.filtros[g] = nuevo;
    document.querySelectorAll(`input[data-grupo="${g}"]`).forEach((cb) => { cb.checked = marcarTodos; });
    renderizar();
  });

  $('panelCuerpo').addEventListener('click', async (e) => {
    const bc = e.target.closest('[data-copiar]');
    if (bc) {
      const r = estado.indice.registros[estado.seleccionado.id];
      const d = r.datos.find((x) => x.col === bc.dataset.copiar);
      if (d) {
        await copiar(d.valor);
        bc.classList.add('copiado'); bc.innerHTML = '<i class="bi bi-check2"></i>';
        setTimeout(() => { bc.classList.remove('copiado'); bc.innerHTML = '<i class="bi bi-copy"></i>'; }, 1200);
      }
      return;
    }
    const ba = e.target.closest('[data-abrir]');
    if (ba) abrirDetalle(+ba.dataset.abrir);
  });
  $('panelFiltro').addEventListener('input', renderDetalle);
  $('panelOcultarVacios').addEventListener('change', renderDetalle);
  $('btnCopiarFicha').addEventListener('click', async () => {
    await copiar(textoFicha(estado.indice.registros[estado.seleccionado.id]));
    aviso('Ficha de servidor copiada', 'bi-clipboard-check');
  });
  $('btnCerrarPanel').addEventListener('click', cerrarDetalle);
  $('fondoPanel').addEventListener('click', cerrarDetalle);

  $('btnExportar').addEventListener('click', exportar);
  $('btnVincular').addEventListener('click', vincular);
  $('btnVincular2').addEventListener('click', vincular);
  $('btnReabrir').addEventListener('click', pedirPermiso);
  $('btnRecargar').addEventListener('click', () => { estado.ultimaModificacion = 0; leerDesdeManejador(false).then(() => aviso('Excel recargado', 'bi-arrow-clockwise')); });
  $('entradaArchivo').addEventListener('change', (e) => { const f = e.target.files[0]; if (f) procesarArchivo(f, false); e.target.value = ''; });

  // SharePoint
  const abrirDialogoSp = () => { prepararDialogoSp(); $('dialogoSp').showModal(); };
  $('btnConectarSp').addEventListener('click', abrirDialogoSp);
  $('btnConfigSp').addEventListener('click', abrirDialogoSp);
  $('btnActualizarSp').addEventListener('click', abrirSharePoint);
  $('btnActualizarSp2').addEventListener('click', abrirSharePoint);
  $('dialogoSp').addEventListener('click', (e) => {
    if (e.target.closest('[data-cerrar-dialogo]') || e.target === $('dialogoSp')) $('dialogoSp').close();
  });
  $('enlaceSp').addEventListener('input', () => {
    const v = $('enlaceSp').value.trim();
    const valido = enlaceValido(v);
    $('enlaceSpError').hidden = !v || valido;
    if (valido) guardarAjuste('buscador-enlace-sp', v);
    else if (!v) { try { localStorage.removeItem('buscador-enlace-sp'); } catch {} } // vacío = enlace predeterminado
    refrescarFavorito();
    actualizarBotonesSp();
  });
  $('marcador').addEventListener('click', (e) => {
    e.preventDefault();
    aviso('Arrastra este botón a la barra de favoritos; se usa en la pestaña de SharePoint', 'bi-bookmark-star');
  });
  $('btnCopiarMarcador').addEventListener('click', async () => {
    await copiar($('marcador').href);
    aviso('Código del favorito copiado', 'bi-clipboard-check');
  });
  $('guardarCache').addEventListener('change', (e) => {
    guardarAjuste('buscador-cache', e.target.checked ? '1' : '0');
    if (!e.target.checked) { borrarCache(); aviso('Se borraron los datos guardados en este equipo', 'bi-trash'); }
  });
  $('btnAbrirSp').addEventListener('click', () => {
    const v = $('enlaceSp').value.trim();
    if (!enlaceValido(v)) { $('enlaceSpError').hidden = false; $('enlaceSp').focus(); return; }
    guardarAjuste('buscador-enlace-sp', v);
    $('dialogoSp').close();
    abrirSharePoint();
  });

  $('btnMenu').addEventListener('click', () => $('app').classList.add('menu-abierto'));
  $('app').addEventListener('click', (e) => { if (e.target === $('app')) $('app').classList.remove('menu-abierto'); });

  function pintarIconoTema() {
    $('btnTema').innerHTML = document.documentElement.classList.contains('dark') ? '<i class="bi bi-sun"></i>' : '<i class="bi bi-moon-stars"></i>';
  }
  $('btnTema').addEventListener('click', () => {
    const oscuro = document.documentElement.classList.toggle('dark');
    try { localStorage.setItem('tema', oscuro ? 'oscuro' : 'claro'); } catch {}
    pintarIconoTema();
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !$('panel').hidden) { cerrarDetalle(); return; }
    const enCampo = /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement?.tagName);
    if (e.key === '/' && !enCampo) { e.preventDefault(); $('busqueda').focus(); $('busqueda').select(); }
  });

  // Arrastrar y soltar el Excel (si el navegador lo permite, también queda vinculado)
  let arrastres = 0;
  window.addEventListener('dragenter', (e) => { if ([...(e.dataTransfer?.types || [])].includes('Files')) { arrastres++; $('zonaSoltar').hidden = false; } });
  window.addEventListener('dragleave', () => { arrastres = Math.max(0, arrastres - 1); if (!arrastres) $('zonaSoltar').hidden = true; });
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', async (e) => {
    e.preventDefault();
    arrastres = 0; $('zonaSoltar').hidden = true;
    const item = e.dataTransfer.items && e.dataTransfer.items[0];
    if (item && item.getAsFileSystemHandle) {
      try {
        const m = await item.getAsFileSystemHandle();
        if (m && m.kind === 'file') { await usarManejador(m, true); return; }
      } catch { /* se lee sin vincular */ }
    }
    const f = e.dataTransfer.files[0];
    if (f) procesarArchivo(f, false);
  });

  // Relee el Excel al volver a la ventana y cada minuto (OneDrive lo actualiza en segundo plano)
  window.addEventListener('focus', () => {
    if (estado.fuente === 'microsoft' && msVinculado()) {
      if (!estado.revisadoMs || Date.now() - estado.revisadoMs > 20000) cargarDesdeMicrosoft(true);
    } else leerDesdeManejador(true);
  });
  setInterval(() => {
    if (document.visibilityState !== 'visible') return;
    if (estado.fuente === 'microsoft' && msVinculado()) cargarDesdeMicrosoft(true);
    else leerDesdeManejador(true);
  }, 60000);

  // Microsoft 365
  const usarMs = () => (msVinculado() ? cargarDesdeMicrosoft(false) : (enlaceValido(enlaceSp()) ? iniciarSesionMs(false) : cargarDesdeMicrosoft(false)));
  $('btnMs').addEventListener('click', usarMs);
  $('btnMsDialogo').addEventListener('click', () => {
    const v = $('enlaceSp').value.trim();
    if (!enlaceValido(v)) { $('enlaceSpError').hidden = false; $('enlaceSp').focus(); return; }
    guardarAjuste('buscador-enlace-sp', v);
    $('dialogoSp').close();
    usarMs();
  });
  $('btnSalirMs').addEventListener('click', cerrarSesionMs);
  $('btnCambiarEnlace').addEventListener('click', () => { prepararDialogoSp(); $('dialogoSp').showModal(); $('enlaceSp').select(); });

  /* ============================================================
     Inicio
     ============================================================ */

  (async function iniciar() {
    // Dentro del marco oculto de la comprobación de Microsoft: no hacer nada (la página principal lee la respuesta)
    if (window !== window.top) return;
    pintarIconoTema();
    try { const v = localStorage.getItem('buscador-vista'); if (VISTAS.some((x) => x.id === v)) estado.vista = v; } catch {}
    const q = /^#q=(.*)$/.exec(location.hash);
    if (q) { const v = decodeURIComponent(q[1]); $('busqueda').value = v; estado.consulta = v; estado.partes = interpretar(v); }

    $('archivoNombre').textContent = 'Sin datos cargados';
    $('archivoMeta').textContent = 'Conecta el Excel desde SharePoint o usa un archivo del equipo.';
    actualizarBotonesSp();

    // Vuelta desde el inicio de sesión de Microsoft
    const vieneDeMs = await completarInicioMs();
    actualizarBotonesMs();
    if (vieneDeMs) {
      sessionStorage.removeItem('buscador-ms-intento');
      guardarAjuste('buscador-fuente', 'microsoft');
      await cargarDesdeMicrosoft(false);
      if (estado.indice) aviso('Conectado con Microsoft 365: el Excel se actualizará solo', 'bi-cloud-check');
      return;
    }

    // Abierto por el favorito: los datos llegan por mensaje en unos segundos
    if (location.hash === '#sharepoint') {
      mostrar('cargando');
      $('textoCargando').textContent = 'Recibiendo el Excel desde SharePoint…';
      setTimeout(() => { if (!estado.indice) mostrarError('No llegaron datos desde SharePoint. Revisa que el Excel abra con tu cuenta; si el enlace cambió, cámbialo aquí.'); }, 25000);
      return;
    }
    mostrar('inicial');

    // Últimos datos recibidos de SharePoint (si se eligió recordarlos)
    if (leerAjuste('buscador-fuente') !== 'local') {
      const c = await leerCache();
      if (c && c.buffer && !estado.indice) {
        await procesarArchivo(new File([c.buffer], c.nombre || 'CONTROL APERTURAS TI.xlsx', { lastModified: c.modificado || Date.now() }), false, 'cache', c.recibido);
      }
    }

    // Conectado con Microsoft 365: trae la última versión (o renueva la sesión sin pedir nada)
    if (msVinculado() && msDisponible) {
      let token = null;
      try { token = await tokenMs(); } catch { /* sin red */ }
      if (token) { await cargarDesdeMicrosoft(!!estado.indice); return; }
      if (!sessionStorage.getItem('buscador-ms-intento')) {
        sessionStorage.setItem('buscador-ms-intento', '1');
        await iniciarSesionMs(true); // vuelve en un instante si la sesión de Microsoft sigue abierta
        return;
      }
      if (!estado.indice) aviso('Pulsa «Actualizar desde SharePoint» para cargar el Excel', 'bi-cloud-arrow-down');
      return;
    }

    // ¿TI ya aprobó la aplicación? Se comprueba sin mostrar nada; si sí, se conecta y carga sola
    if (await comprobarMsEnSegundoPlano()) {
      guardarAjuste('buscador-fuente', 'microsoft');
      actualizarBotonesMs();
      await cargarDesdeMicrosoft(!!estado.indice);
      if (estado.indice) aviso('Conectado con Microsoft 365: el Excel se carga y actualiza solo', 'bi-cloud-check');
      return;
    }
    if (estado.indice) return;

    if (!soportaVinculo) return;
    let m = null;
    try { m = await leerManejador(); } catch { /* sin IndexedDB */ }
    if (!m) return;
    estado.manejador = m;
    $('archivoNombre').textContent = m.name;
    const permiso = await m.queryPermission({ mode: 'read' });
    if (permiso === 'granted') {
      await leerDesdeManejador(false);
    } else {
      $('archivoMeta').textContent = 'Archivo vinculado. Pulsa «Abrir archivo vinculado» para leer la última versión.';
      $('btnReabrir').hidden = false;
      $('btnReabrir').innerHTML = `<i class="bi bi-unlock"></i> Abrir ${esc(m.name)}`;
    }
  })();
})();
