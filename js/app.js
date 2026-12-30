/*
  ============================================================================
  SEGUIMIENTO DE CARTA DE AGREGADOS — js/app.js
  ----------------------------------------------------------------------------
  Autor:        Guillermo Navarrete (gnavarrete@amhi.mx)
  Proyecto:     Sistema de altas, bajas, cambios y consultas de servicios
                agregados. Sustituye la hoja "AGREGADOS 2026" del Excel.
  Base de datos: Supabase (proyecto "seguimiento-agregados", us-east-2).
                La conexión la tomo de config.js (URL y llave pública anon).
  Publicación:  GitHub Pages — https://erosamhi2026.github.io/seguimiento-agregados/

  Este es el archivo principal. Aquí está toda la lógica de la página.
  Tipos de usuario que manejo:
    • Normal ........ consulta, captura, edita, da de baja, catálogos.
    • Administrador . además ve "Correos y respaldo" (tabla administradores).
    • Vista ......... solo "Por proveedor": ve pendientes, descarga el Excel
                      concentrado y marca "Solicitado al proveedor"
                      (tabla usuarios_vista).
  La base de datos también aplica estas reglas (RLS); lo de la pantalla es
  solo para que cada quien vea lo que le toca.

  Cómo está organizado (busca estos títulos dentro del archivo):
     1. Utilidades (fechas en hora de México, texto, avisos)
     2. Conexión a Supabase y sesión
     3. Catálogos en memoria
     4. Componentes: lista seleccionable, calendario, autocompletado tipo Excel
   4.4 Copiar para correo
     5. Formulario de agregado (alta y edición) + CPT automático por catálogo
     6. Consulta (tabla, filtros, indicadores, exportar)
     7. Acciones por registro (cargar, editar, baja, historial)
     8. Catálogos (pantalla)
     9. Correos y respaldo (pantalla, solo administrador)
        Pendientes por proveedor (modo vista)
    10. Navegación y arranque
  ============================================================================
*/
(function () {
  'use strict';

  /* =========================================================================
     1. UTILIDADES
     ========================================================================= */
  var TZ = 'America/Mexico_City';
  var DIAS_LIMITE = 4;
  var ESTATUS = { PEND: 'PENDIENTE', CARG: 'CARGADO', ACL: 'ACLARACIÓN SERVICIO NO BRINDADO' };
  var OPS = { OK: 'COMPLETADO', TIEMPO: 'EN TIEMPO', CAMBIO: 'CAMBIO DE ESTATUS OPERACIONES' };
  var MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  function nombreMes(m) {
    var n = +m;
    if (!Number.isInteger(n) || n < 1 || n > 12) return '';
    return MESES[n - 1].charAt(0).toUpperCase() + MESES[n - 1].slice(1);
  }
  function esTipoFarmacia(nombre) {
    var n = norm(nombre);
    return n.indexOf('MEDICAMENTO') >= 0 || n.indexOf('FARMACIA') >= 0;
  }

  function $(sel, root) { return (root || document).querySelector(sel); }
  function $$(sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); }
  // Escapo texto antes de meterlo al HTML para que nadie pueda inyectar código con un nombre o una nota.
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  // Normaliza para comparar: sin acentos, mayúsculas, sin espacios dobles
  // Normalizo texto para comparar: sin acentos, en mayúsculas y sin espacios dobles (así "Óptica" = "OPTICA").
  function norm(s) {
    return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[\s\u00A0]+/g, ' ').trim().toUpperCase();
  }
  // Igual que norm() pero además quito todo lo que no sea letra o número; lo uso para detectar nombres repetidos.
  function compact(s) { return norm(s).replace(/[^A-Z0-9]/g, ''); }
  // Quito espacios de más (incluidos los espacios "duros" que venían pegados del Excel).
  function limpiar(s) { return String(s == null ? '' : s).replace(/[\s\u00A0]+/g, ' ').trim(); }
  // Espero a que el usuario deje de teclear unos milisegundos antes de ejecutar la función (para no consultar en cada letra).
  function debounce(fn, ms) { var t; return function () { var a = arguments, me = this; clearTimeout(t); t = setTimeout(function () { fn.apply(me, a); }, ms); }; }
  // Devuelvo el SVG de un ícono del "sprite" que está al inicio de index.html.
  function icon(id, cls) { return '<svg' + (cls ? ' class="' + cls + '"' : '') + ' aria-hidden="true"><use href="#' + id + '"/></svg>'; }

  // Fechas: siempre 'AAAA-MM-DD' (como las guarda la base), en hora de México
  // Fecha de hoy en hora de México, formato AAAA-MM-DD (como la guarda la base).
  function hoyISO() {
    return new Intl.DateTimeFormat('en-CA', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
  }
  // Año en curso en hora de México; es el valor por defecto de "Año surtido".
  function anioActual() { return +hoyISO().slice(0, 4); }
  // Convierto AAAA-MM-DD a dd/mm/aaaa para mostrarla en pantalla.
  function isoADMY(iso) { if (!iso) return ''; var p = String(iso).slice(0, 10).split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
  // Reviso que una fecha exista de verdad (por ejemplo, que no sea 31/02).
  function isoValida(y, m, d) {
    var dt = new Date(Date.UTC(y, m - 1, d));
    return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d;
  }
  function pad2(n) { return (n < 10 ? '0' : '') + n; }
  // Armo la fecha AAAA-MM-DD a partir de año, mes y día.
  function aISO(y, m, d) { return y + '-' + pad2(m) + '-' + pad2(d); }
  // Acepta 5/3/26, 05/03/2026, 5-3-2026, 05032026 → '2026-03-05'
  // Leo lo que el usuario escribió (5/3/26, 05/03/2026, 05032026) y lo convierto a AAAA-MM-DD; si no es válida regreso "invalid".
  function dmyAISO(txt) {
    var s = String(txt || '').trim();
    if (!s) return null;
    var m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2}|\d{4})$/) || s.match(/^(\d{2})(\d{2})(\d{4})$/);
    if (!m) return 'invalid';
    var d = +m[1], mo = +m[2], y = +m[3];
    if (m[3].length === 2) y = 2000 + y;
    if (y < 2000 || y > 2100 || !isoValida(y, mo, d)) return 'invalid';
    return aISO(y, mo, d);
  }
  // Cuento los días naturales entre dos fechas.
  function diasEntre(isoA, isoB) {
    var a = isoA.split('-'), b = isoB.split('-');
    return Math.round((Date.UTC(+b[0], b[1] - 1, +b[2]) - Date.UTC(+a[0], a[1] - 1, +a[2])) / 86400000);
  }
  // Muestro fecha y hora de un registro (historial, bajas) en hora de México.
  function fechaHora(ts) {
    if (!ts) return '';
    return new Date(ts).toLocaleString('es-MX', { timeZone: TZ, day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' });
  }

  // Estatus operaciones igual que la fórmula del Excel / la vista de la base
  // Calculo el ESTATUS OPERACIONES igual que la fórmula del Excel original: COMPLETADO si ya se cargó, EN TIEMPO hasta 4 días, si no CAMBIO DE ESTATUS OPERACIONES.
  function estatusOps(fechaSolicitud, estatus, fechaCarga) {
    if (fechaCarga || estatus === ESTATUS.CARG) return { ops: OPS.OK, dias: null };
    if (!fechaSolicitud) return { ops: '', dias: null };
    var d = diasEntre(fechaSolicitud, hoyISO());
    return { ops: d <= DIAS_LIMITE ? OPS.TIEMPO : OPS.CAMBIO, dias: d };
  }
  // Pinto la etiqueta de color del estatus operaciones (verde, ámbar o rojo) con los días transcurridos.
  function badgeOps(ops, dias) {
    var cls = ops === OPS.OK ? 'ok' : ops === OPS.TIEMPO ? 'warn' : ops === OPS.CAMBIO ? 'bad' : 'neutral';
    var txt = ops === OPS.OK ? 'Completado' : ops === OPS.TIEMPO ? 'En tiempo' : ops === OPS.CAMBIO ? 'Cambio de estatus' : '—';
    return '<span class="badge ' + cls + '" title="' + esc(ops) + '">' + txt + '</span>' +
      (dias != null && ops !== OPS.OK ? '<div class="days">' + dias + (dias === 1 ? ' día' : ' días') + '</div>' : '');
  }
  // Etiqueta azul "Solicitado al proveedor" que ven los usuarios normales en Consulta.
  function marcaSolicitado(r) {
    if (!r.solicitado_proveedor) return '';
    return '<div class="mt-8"><span class="badge info" title="' + esc('Solicitado el ' + fechaHora(r.solicitado_en) + (r.solicitado_por ? ' por ' + r.solicitado_por : '')) + '">Solicitado al proveedor</span></div>';
  }
  // Etiqueta del estatus (Cargado / Pendiente / Aclaración).
  function badgeEstatus(est) {
    if (est === ESTATUS.CARG) return '<span class="badge ok plain">Cargado</span>';
    if (est === ESTATUS.PEND) return '<span class="badge neutral plain">Pendiente</span>';
    return '<span class="badge info plain" title="' + esc(est) + '">Aclaración</span>';
  }

  // Avisos (toast)
  // Muestro los avisos que aparecen abajo a la derecha (verde = bien, rojo = error).
  function toast(tipo, titulo, detalle) {
    var box = $('#toasts');
    var el = document.createElement('div');
    el.className = 'toast ' + tipo;
    el.setAttribute('role', tipo === 'bad' ? 'alert' : 'status');
    el.innerHTML = '<span class="t-ic">' + icon(tipo === 'ok' ? 'i-check' : tipo === 'bad' ? 'i-alert' : 'i-info') + '</span>' +
      '<div><b>' + esc(titulo) + '</b>' + (detalle ? '<span>' + esc(detalle) + '</span>' : '') + '</div>';
    box.appendChild(el);
    setTimeout(function () { el.remove(); }, tipo === 'bad' ? 9000 : 4500);
  }

  // Traduce errores de la base a mensajes claros
  // Traduzco los errores técnicos de Supabase a mensajes entendibles para el usuario.
  function mensajeError(err) {
    if (!err) return 'Error desconocido.';
    var m = (err.message || String(err));
    var code = err.code || '';
    if (/Failed to fetch|NetworkError|network/i.test(m)) return 'Sin conexión con la base de datos. Revisa tu internet e inténtalo de nuevo.';
    if (code === '23505') return 'Ese nombre ya existe en el catálogo.';
    if (/chk_fecha_carga_posterior/.test(m)) return 'La fecha de carga no puede ser anterior a la fecha de solicitud.';
    if (/chk_sin_blancos/.test(m)) return 'Faltan datos obligatorios (contrarrecibo, NUR, CPT o descripción).';
    if (/chk_baja_completa/.test(m)) return 'Para dar de baja hay que escribir el motivo.';
    if (code === '42501' || /permission denied|row-level security/i.test(m)) return 'Tu usuario no tiene permiso para esta acción.';
    if (/JWT|token/i.test(m)) return 'Tu sesión expiró. Vuelve a iniciar sesión.';
    if (/No se permite borrar/.test(m)) return 'Los registros no se borran: usa “Dar de baja”.';
    return m;
  }

  // Diálogo de confirmación que devuelve una promesa
  // Ventana de confirmación (Sí / Cancelar) que regresa una promesa con la respuesta.
  function confirmar(titulo, html, textoSi, peligro) {
    return new Promise(function (resolve) {
      var dlg = $('#dlg-confirm');
      $('#dlg-confirm-title').textContent = titulo;
      $('#dlg-confirm-body').innerHTML = html;
      var si = $('#dlg-confirm-yes'), no = $('#dlg-confirm-no');
      si.textContent = textoSi || 'Continuar';
      si.className = peligro ? 'btn-danger' : 'btn-primary';
      function fin(v) { si.onclick = no.onclick = null; dlg.onclose = null; if (dlg.open) dlg.close(); resolve(v); }
      si.onclick = function () { fin(true); };
      no.onclick = function () { fin(false); };
      dlg.onclose = function () { resolve(false); };
      dlg.showModal();
      si.focus();
    });
  }

  // Pongo un botón en modo "Guardando…" mientras espero a la base, para evitar doble clic.
  function cargando(btn, on, texto) {
    if (!btn) return;
    if (on) { btn.dataset.html = btn.innerHTML; btn.disabled = true; btn.innerHTML = '<span class="spinner"></span>' + esc(texto || 'Guardando…'); }
    else { btn.disabled = false; if (btn.dataset.html) btn.innerHTML = btn.dataset.html; }
  }

  /* =========================================================================
     2. CONEXIÓN Y SESIÓN
     ========================================================================= */
  var CFG = window.APP_CONFIG || {};
  var sb = null;
  var state = {
    user: null,
    cat: { clientes: [], proveedores: [], solicitantes: [], tipos_servicio: [] },
    byId: { clientes: {}, proveedores: {}, solicitantes: {}, tipos_servicio: {} },
    anios: [],
    iniciado: {},
    admin: false,
    vista: false,
    catalogoCPT: false,
    consultaSucia: true
  };
  var CATALOGOS = [
    { key: 'clientes', titulo: 'Clientes', singular: 'cliente' },
    { key: 'proveedores', titulo: 'Proveedores', singular: 'proveedor' },
    { key: 'solicitantes', titulo: 'Solicitantes', singular: 'solicitante' },
    { key: 'tipos_servicio', titulo: 'Tipos de servicio', singular: 'tipo de servicio' }
  ];

  // Reviso que config.js tenga la URL y la llave reales de Supabase (y no los textos de ejemplo).
  function configurado() {
    return CFG.SUPABASE_URL && CFG.SUPABASE_ANON_KEY &&
      !/TU-PROYECTO|PEGA_AQUI/i.test(CFG.SUPABASE_URL + CFG.SUPABASE_ANON_KEY) && window.supabase;
  }

  // Cambio entre las tres pantallas generales: configuración pendiente, inicio de sesión y sistema.
  function mostrar(cual) {
    $('#setup').hidden = cual !== 'setup';
    $('#login').hidden = cual !== 'login';
    $('#app').hidden = cual !== 'app';
  }

  // Conecto el formulario de inicio de sesión (correo y contraseña de Supabase Auth) y el botón de salir.
  function iniciarSesionUI() {
    $('#login-form').addEventListener('submit', async function (e) {
      e.preventDefault();
      var email = $('#login-email').value.trim(), pass = $('#login-pass').value;
      var err = $('#login-error');
      err.hidden = true;
      if (!email || !pass) { err.textContent = 'Escribe tu correo y contraseña.'; err.hidden = false; return; }
      var btn = $('#login-btn');
      cargando(btn, true, 'Entrando…');
      var r = await sb.auth.signInWithPassword({ email: email, password: pass });
      cargando(btn, false);
      if (r.error) {
        err.textContent = /Invalid login/i.test(r.error.message) ? 'Correo o contraseña incorrectos.' : mensajeError(r.error);
        err.hidden = false;
      }
    });
    $('#logout').addEventListener('click', async function () {
      await sb.auth.signOut();
    });
  }

  // Todo lo que pasa al iniciar sesión: averiguo el tipo de usuario, cargo catálogos y abro la pantalla que toca.
  async function alEntrar(session) {
    state.user = session.user;
    var email = state.user.email || '';
    var av = $('#user-avatar');
    av.textContent = email.slice(0, 2).toUpperCase();
    av.title = email;
    await revisarAdmin();
    if (!state.vista) await revisarCatalogoCPT();
    mostrar('app');
    try {
      await cargarCatalogos();
    } catch (e) {
      toast('bad', 'No se pudieron cargar los catálogos', mensajeError(e));
    }
    enrutar();
    actualizarContadorNav();
  }

  // Solo los administradores ven "Correos y respaldo" (la base también lo protege)
  // Pregunto a la base si el usuario es administrador (tabla administradores) o usuario de vista (tabla usuarios_vista). La base también lo valida por su lado.
  async function revisarAdmin() {
    var r = await sb.rpc('es_admin');
    if (!r.error) {
      state.admin = r.data === true;
    } else {
      // Si no se pudo preguntar, decide la propia base: solo un administrador
      // puede leer los destinatarios (a los demás les regresa la lista vacía).
      var d = await sb.from('destinatarios_alerta').select('id').limit(1);
      state.admin = !d.error && d.data.length > 0;
    }
    // ¿Usuario de vista? (si aún no se corre 04_modo_vista.sql, nadie lo es)
    var v = await sb.rpc('es_vista');
    state.vista = !v.error && v.data === true;
    if (state.vista) state.admin = false;
    prepararPestanas();
  }

  // ¿Existe el catálogo de procedimientos? (tabla catalogo_procedimientos)
  // Veo si existe el catálogo de procedimientos; si existe, el CPT llena solo el tipo y la descripción.
  async function revisarCatalogoCPT() {
    var r = await sb.from('catalogo_procedimientos').select('id', { count: 'exact', head: true });
    state.catalogoCPT = !r.error && (r.count || 0) > 0;
  }

  // Pestaña "Por proveedor" (todos) y pestañas visibles según el tipo de usuario
  // Muestro u oculto pestañas según el tipo de usuario (vista solo ve "Por proveedor"; Correos solo el administrador).
  function prepararPestanas() {
    var nav = $('.nav');
    if (!$('.tab[data-view="proveedores"]', nav)) {
      var a = document.createElement('a');
      a.className = 'tab'; a.href = '#proveedores'; a.dataset.view = 'proveedores';
      a.innerHTML = icon('i-truck') + 'Por proveedor';
      nav.insertBefore(a, $('.tab[data-view="catalogos"]', nav));
    }
    if (!$('#view-proveedores')) {
      var sec = document.createElement('section');
      sec.id = 'view-proveedores'; sec.className = 'view'; sec.dataset.view = 'proveedores'; sec.hidden = true;
      $('main').appendChild(sec);
    }
    $$('.nav .tab').forEach(function (t) {
      var vw = t.dataset.view;
      t.hidden = state.vista ? (vw !== 'proveedores' && vw !== 'actualizar') : (vw === 'correos' && !state.admin);
    });
    var sub = $('#app .brand-sub');
    if (sub) sub.textContent = state.vista ? 'Modo vista · pendientes por proveedor' : 'Carta de agregados · servicios surtidos';
  }

  /* =========================================================================
     3. CATÁLOGOS EN MEMORIA
     ========================================================================= */
  // Traigo clientes, proveedores, solicitantes, tipos de servicio y años surtidos y los guardo en memoria para las listas.
  async function cargarCatalogos() {
    var res = await Promise.all(CATALOGOS.map(function (c) {
      return sb.from(c.key).select('id,nombre,activo').order('nombre');
    }).concat([sb.from('v_anios_surtido').select('anio')]));
    CATALOGOS.forEach(function (c, i) {
      if (res[i].error) throw res[i].error;
      state.cat[c.key] = res[i].data;
      state.byId[c.key] = {};
      res[i].data.forEach(function (x) { state.byId[c.key][x.id] = x; });
    });
    var an = res[CATALOGOS.length];
    if (an.error) throw an.error;
    state.anios = an.data.map(function (x) { return x.anio; });
    for (var y = 2025; y <= anioActual(); y++) {
      if (state.anios.indexOf(y) < 0) state.anios.push(y);
    }
    state.anios.sort(function (a, b) { return b - a; });
    document.dispatchEvent(new CustomEvent('catalogos'));
  }
  // Regreso el nombre de un catálogo a partir de su id.
  function nombreDe(cat, id) { var x = state.byId[cat][id]; return x ? x.nombre : ''; }

  // Doy de alta un nombre nuevo en un catálogo (o lo reactivo si estaba desactivado).
  async function altaCatalogo(cat, nombre) {
    nombre = limpiar(nombre).toUpperCase();
    if (!nombre) throw new Error('Escribe un nombre.');
    var existe = state.cat[cat].filter(function (x) { return norm(x.nombre) === norm(nombre); })[0];
    if (existe) {
      if (!existe.activo) {
        var r0 = await sb.from(cat).update({ activo: true }).eq('id', existe.id).select().single();
        if (r0.error) throw r0.error;
        await cargarCatalogos();
        toast('ok', 'Reactivado en el catálogo', existe.nombre);
        return state.byId[cat][existe.id];
      }
      return existe;
    }
    var r = await sb.from(cat).insert({ nombre: nombre }).select().single();
    if (r.error) throw r.error;
    await cargarCatalogos();
    toast('ok', 'Dado de alta', nombre);
    return r.data;
  }

  // Nombre visible del usuario en sesión (nombre completo si existe en metadata, si no su correo).
  function nombreUsuarioActual() {
    if (!state.user) return '';
    var m = state.user.user_metadata || {};
    return limpiar(m.full_name || m.name || state.user.email || '').toUpperCase();
  }

  // Abre una ventana con la información completa de los registros existentes para un NUR.
  async function verInfoNur(nur) {
    var dlg = $('#dlg-nur'), sub = $('#dlg-nur-sub'), body = $('#dlg-nur-body');
    if (!dlg) return;
    sub.textContent = 'NUR ' + nur;
    body.innerHTML = '<div class="notice info"><span class="spinner" style="width:14px;height:14px"></span><span>Consultando información en la base…</span></div>';
    dlg.showModal();
    var r = await sb.from('v_agregados').select('*').eq('nur', nur).eq('eliminado', false).order('fecha_solicitud', { ascending: false }).order('id', { ascending: false });
    if (r.error) {
      body.innerHTML = '<div class="notice bad">' + icon('i-alert') + '<span>No se pudo consultar: ' + esc(mensajeError(r.error)) + '</span></div>';
      return;
    }
    if (!r.data.length) {
      body.innerHTML = '<div class="notice warn">' + icon('i-info') + '<span>No se encontraron registros activos con el NUR <b>' + esc(nur) + '</b>.</span></div>';
      return;
    }
    sub.textContent = 'NUR ' + nur + ' · ' + r.data.length + (r.data.length === 1 ? ' registro encontrado' : ' registros encontrados');
    body.innerHTML =
      (r.data.length > 1 ? '<div class="toolbar" style="margin-bottom:12px"><span class="grow"></span><button type="button" class="btn-primary btn-sm" data-nur-copiar-todo>' + icon('i-copy') + 'Copiar todos para correo</button></div>' : '') +
      '<ul class="hist">' + r.data.map(function (x, i) {
      var fila = function (k, v) { return '<tr><td>' + k + '</td><td>' + v + '</td></tr>'; };
      return '<li>' +
        '<div class="h-top">' +
          '<span class="h-op">' + esc(x.cpt + ' · ' + x.descripcion) + '</span>' +
          '<span class="row">' + badgeEstatus(x.estatus) + ' ' + badgeOps(x.estatus_operaciones, null) +
            '<button type="button" class="btn-ghost btn-sm" data-nur-copiar="' + i + '">' + icon('i-copy') + 'Copiar para correo</button>' +
          '</span>' +
        '</div>' +
        '<table>' +
          fila('Año surtido', esc(x.anio_surtido)) +
          (x.mes_surtido ? fila('Mes surtido', esc(nombreMes(x.mes_surtido))) : '') +
          fila('Cliente', esc(x.cliente)) +
          fila('Proveedor', esc(x.proveedor)) +
          fila('Contrarrecibo', '<span class="mono">' + esc(x.contrarrecibo || '—') + '</span>') +
          (x.id_ticket ? fila('ID Ticket', '<span class="mono">' + esc(x.id_ticket) + '</span>') : '') +
          fila('Tipo de servicio', esc(x.tipo_servicio)) +
          fila('Solicitante', esc(x.solicitante)) +
          fila('Fecha solicitud', isoADMY(x.fecha_solicitud)) +
          fila('Fecha de carga', x.fecha_carga ? isoADMY(x.fecha_carga) : '—') +
          (x.solicitado_proveedor ? fila('Solicitado al proveedor', 'Sí' + (x.solicitado_en ? ' · ' + fechaHora(x.solicitado_en) : '')) : '') +
          (x.notas ? fila('Notas', esc(x.notas)) : '') +
        '</table>' +
      '</li>';
    }).join('') + '</ul>';
    var btnTodo = $('[data-nur-copiar-todo]', body);
    if (btnTodo) btnTodo.addEventListener('click', function () { copiarParaCorreo(r.data); });
    $$('[data-nur-copiar]', body).forEach(function (b) {
      b.addEventListener('click', function () { copiarParaCorreo([r.data[+b.dataset.nurCopiar]]); });
    });
  }

  // Obtiene (o da de alta automáticamente en solicitantes) el ID correspondiente al usuario en sesión.
  async function obtenerSolicitanteUsuarioId() {
    var nombre = nombreUsuarioActual();
    if (!nombre) throw new Error('No se pudo identificar al usuario de la sesión.');
    var item = buscarEnCatalogo('solicitantes', nombre);
    if (item && item.activo) return item.id;
    var creado = await altaCatalogo('solicitantes', nombre);
    return creado.id;
  }

  // Busca nombres parecidos para evitar duplicados (STAR MEDICA vs STAR MÉDICA, etc.)
  // Distancia de Levenshtein: cuántas letras hay que cambiar para pasar de un texto a otro. La uso para detectar nombres parecidos.
  function lev(a, b) {
    if (a === b) return 0;
    var m = a.length, n = b.length, prev = [], cur, i, j;
    for (j = 0; j <= n; j++) prev[j] = j;
    for (i = 1; i <= m; i++) {
      cur = [i];
      for (j = 1; j <= n; j++) cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = cur;
    }
    return prev[n];
  }
  var VACIAS = ['SA', 'DE', 'CV', 'DEL', 'LA', 'EL', 'LOS', 'LAS', 'Y', 'SC', 'SAS', 'RL', 'SAPI'];
  // Saco las palabras importantes de un nombre (sin SA, DE, CV, etc.).
  function claves(n) {
    return norm(n).split(/[^A-Z0-9]+/).filter(function (w) { return w.length >= 3 && VACIAS.indexOf(w) < 0; });
  }
  // Busco nombres parecidos en un catálogo para avisar antes de crear un duplicado (STAR MEDICA vs STAR MÉDICA).
  function parecidos(cat, nombre) {
    var c = compact(nombre);
    if (c.length < 3) return [];
    var k = claves(nombre);
    return state.cat[cat].filter(function (x) {
      var o = compact(x.nombre);
      if (o === c) return true;
      var kx = claves(x.nombre);
      if (k.length >= 2 && kx.length >= 2 && k[0] === kx[0] && k[1] === kx[1]) return true;
      if (c.length >= 5 && (o.indexOf(c) >= 0 || c.indexOf(o) >= 0)) return true;
      return c.length >= 6 && lev(o, c) <= 2;
    });
  }

  /* =========================================================================
     4. COMPONENTES
     ========================================================================= */

  // Las ventanas flotantes se colocan con position:fixed dentro del <dialog>
  // abierto (o del <body>), para que nunca queden recortadas.
  var popAbierto = null;
  // Las ventanitas flotantes se pegan al diálogo abierto o al body, para que nunca queden recortadas.
  function capaPara(el) { return el.closest('dialog[open]') || document.body; }
  // Coloco una ventanita flotante debajo (o arriba si no cabe) del campo que la abrió.
  function colocar(anchor, pop, opts) {
    opts = opts || {};
    var r = anchor.getBoundingClientRect();
    var vw = window.innerWidth, vh = window.innerHeight;
    var w = Math.max(r.width, opts.minWidth || 0);
    if (opts.width) w = opts.width;
    w = Math.min(w, vw - 16);
    var left = opts.alignRight ? r.right - w : r.left;
    left = Math.max(8, Math.min(left, vw - w - 8));
    pop.style.position = 'fixed';
    pop.style.left = left + 'px';
    pop.style.width = w + 'px';
    pop.style.right = 'auto';
    var abajo = vh - r.bottom, arriba = r.top;
    var alto = Math.min(pop.scrollHeight || 320, 360);
    if (abajo < alto + 12 && arriba > abajo) {
      pop.style.top = 'auto';
      pop.style.bottom = (vh - r.top + 6) + 'px';
    } else {
      pop.style.bottom = 'auto';
      pop.style.top = (r.bottom + 6) + 'px';
    }
  }
  // Abro una ventanita flotante y la cierro si el usuario da clic afuera.
  function abrirPop(anchor, pop, opts, alCerrar) {
    cerrarPop();
    capaPara(anchor).appendChild(pop);
    colocar(anchor, pop, opts);
    function recolocar(e) { if (e && e.target && pop.contains(e.target)) return; colocar(anchor, pop, opts); }
    function fuera(e) { if (!pop.contains(e.target) && !anchor.contains(e.target)) cerrarPop(); }
    window.addEventListener('scroll', recolocar, true);
    window.addEventListener('resize', recolocar);
    document.addEventListener('mousedown', fuera, true);
    document.addEventListener('touchstart', fuera, true);
    popAbierto = {
      pop: pop,
      cerrar: function () {
        window.removeEventListener('scroll', recolocar, true);
        window.removeEventListener('resize', recolocar);
        document.removeEventListener('mousedown', fuera, true);
        document.removeEventListener('touchstart', fuera, true);
        pop.remove();
        popAbierto = null;
        if (alCerrar) alCerrar();
      },
      recolocar: function () { colocar(anchor, pop, opts); }
    };
    return popAbierto;
  }
  // Cierro la ventanita flotante abierta, si hay.
  function cerrarPop() { if (popAbierto) popAbierto.cerrar(); }

  // Resalto en la lista la parte del texto que coincide con lo que se está buscando.
  function resaltar(nombre, q) {
    if (!q) return esc(nombre);
    var n = norm(nombre), nq = norm(q), i = n.indexOf(nq);
    if (i < 0) return esc(nombre);
    return esc(nombre.slice(0, i)) + '<mark>' + esc(nombre.slice(i, i + q.length)) + '</mark>' + esc(nombre.slice(i + q.length));
  }

  /* ---------- 4.1 Lista seleccionable con búsqueda (cliente, proveedor, solicitante) ---------- */
  // Lista seleccionable con buscador (cliente, proveedor, solicitante). No permite texto libre; si no existe, deja darlo de alta.
  function Combo(host, opts) {
    var valor = opts.value == null ? null : opts.value;
    var cat = opts.catalog;
    host.innerHTML = '<button type="button" class="combo-btn" aria-haspopup="listbox" aria-expanded="false">' +
      '<span class="value"></span>' + icon('i-chev') + '</button>';
    var btn = host.firstChild, label = btn.firstChild;

    function pintar() {
      var it = valor != null ? state.byId[cat][valor] : null;
      if (it) { label.textContent = it.nombre + (it.activo ? '' : ' (inactivo)'); label.classList.remove('placeholder'); }
      else { label.textContent = opts.emptyLabel || 'Selecciona…'; label.classList.toggle('placeholder', !opts.emptyLabel); }
      btn.title = it ? it.nombre : '';
    }
    function opciones(q) {
      var nq = norm(q);
      var lista = state.cat[cat].filter(function (x) { return x.activo || x.id === valor || opts.includeInactive; });
    if (nq) {
        lista = lista.filter(function (x) {
          if (norm(x.nombre).indexOf(nq) >= 0) return true;
          return cat === 'proveedores' && equivalentesProveedor(x.nombre).some(function (al) { return norm(al).indexOf(nq) >= 0; });
        }).sort(function (a, b) {
          return (norm(b.nombre).indexOf(nq) === 0) - (norm(a.nombre).indexOf(nq) === 0) || a.nombre.localeCompare(b.nombre);
        });
      }
      if (opts.emptyLabel && !nq) lista = [{ id: null, nombre: opts.emptyLabel, activo: true }].concat(lista);
      return lista;
    }
    function abrir(textoInicial) {
      if (popAbierto && popAbierto.pop._host === host) return;
      var pop = document.createElement('div');
      pop._host = host;
      pop.className = 'pop';
      pop.innerHTML = '<div class="pop-search"><input class="field" placeholder="Buscar…" aria-label="Buscar" autocomplete="off" spellcheck="false" /></div>' +
        '<ul class="pop-list" role="listbox"></ul>' + (opts.allowAdd ? '<div class="pop-foot" hidden><button type="button">' + icon('i-plus') + '<span></span></button></div>' : '');
      var input = $('input', pop), ul = $('ul', pop), foot = $('.pop-foot', pop);
      var activo = 0, lista = [];
      function render() {
        var q = input.value;
        lista = opciones(q);
        if (activo >= lista.length) activo = Math.max(0, lista.length - 1);
        ul.innerHTML = lista.length ? lista.map(function (x, i) {
          var alHit = (cat === 'proveedores' && limpiar(q) && norm(x.nombre).indexOf(norm(q)) < 0)
            ? equivalentesProveedor(x.nombre).filter(function (al) { return norm(al).indexOf(norm(q)) >= 0; })[0] : '';
          return '<li role="option" data-i="' + i + '" aria-selected="' + (x.id === valor) + '" class="' + (i === activo ? 'active' : '') + '">' +
            resaltar(x.nombre, x.id == null ? '' : q) +
            (alHit ? ' <span class="badge info plain">alias: ' + esc(alHit) + '</span>' : '') +
            (x.activo ? '' : ' <span class="badge neutral plain">inactivo</span>') + '</li>';
        }).join('') : '<li class="none">Sin coincidencias</li>';
        if (foot) {
          var exacto = state.cat[cat].some(function (x) { return norm(x.nombre) === norm(q); });
          foot.hidden = !limpiar(q) || exacto;
          $('span', foot).textContent = 'Dar de alta “' + limpiar(q).toUpperCase() + '”';
        }
        var act = $('li.active', ul); if (act) act.scrollIntoView({ block: 'nearest' });
        if (popAbierto) popAbierto.recolocar();
      }
      function elegir(i) {
        var x = lista[i]; if (!x) return;
        valor = x.id; pintar(); cerrarPop(); btn.focus();
        if (opts.onChange) opts.onChange(valor);
      }
      ul.addEventListener('mousedown', function (e) { e.preventDefault(); });
      ul.addEventListener('click', function (e) { var li = e.target.closest('li[data-i]'); if (li) elegir(+li.dataset.i); });
      input.addEventListener('input', function () { activo = 0; render(); });
      input.addEventListener('keydown', function (e) {
        if (e.key === 'ArrowDown') { e.preventDefault(); activo = Math.min(activo + 1, lista.length - 1); render(); }
        else if (e.key === 'ArrowUp') { e.preventDefault(); activo = Math.max(activo - 1, 0); render(); }
        else if (e.key === 'Enter') { e.preventDefault(); if (lista.length) elegir(activo); else if (foot && !foot.hidden) $('button', foot).click(); }
        else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); cerrarPop(); btn.focus(); }
        else if (e.key === 'Tab') { if (lista.length && limpiar(input.value)) elegir(activo); else cerrarPop(); }
      });
      if (foot) $('button', foot).addEventListener('click', async function () {
        var nombre = limpiar(input.value).toUpperCase();
        var par = similaresCatalogo(cat, nombre).filter(function (x) { return norm(x.nombre) !== norm(nombre); });
        cerrarPop();
        var msg = par.length
          ? '<div class="notice warn">' + icon('i-alert') + '<span>Ya existen nombres similares: <b>' + par.slice(0, 5).map(function (x) { return esc(x.nombre); }).join('</b>, <b>') + '</b>. Si es el mismo, cancela y elígelo de la lista.</span></div>'
          : '<p class="card-hint">Se agregará como nuevo registro en el catálogo para todos los usuarios.</p>';
        var ok = await confirmar('¿Autorizar alta de “' + nombre + '”?', msg, 'Autorizar y dar de alta');
        if (!ok) { btn.focus(); return; }
        try {
          var nuevo = await altaCatalogo(cat, nombre);
          valor = nuevo.id; pintar(); btn.focus();
          if (opts.onChange) opts.onChange(valor);
        } catch (err) { toast('bad', 'No se pudo dar de alta', mensajeError(err)); }
      });
      abrirPop(btn, pop, { minWidth: 280 }, function () { btn.setAttribute('aria-expanded', 'false'); host.classList.remove('open'); });
      btn.setAttribute('aria-expanded', 'true');
      host.classList.add('open');
      input.value = textoInicial || '';
      var sel = opciones('').findIndex(function (x) { return x.id === valor; });
      activo = textoInicial ? 0 : Math.max(0, sel);
      render();
      input.focus();
    }
    btn.addEventListener('click', function () { if (host.classList.contains('open')) cerrarPop(); else abrir(); });
    btn.addEventListener('keydown', function (e) {
      if (e.key === 'ArrowDown' || e.key === 'Enter' || e.key === ' ') { e.preventDefault(); abrir(); }
      else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) { e.preventDefault(); abrir(e.key); }
      else if ((e.key === 'Backspace' || e.key === 'Delete') && opts.emptyLabel) { valor = null; pintar(); if (opts.onChange) opts.onChange(null); }
    });
    document.addEventListener('catalogos', pintar);
    pintar();
    return {
      get: function () { return valor; },
      set: function (v) { valor = v == null ? null : v; pintar(); },
      focus: function () { btn.focus(); },
      el: btn
    };
  }

  // Selector múltiple con búsqueda y casillas (para catálogos o listas personalizadas).
  function ComboMulti(host, opts) {
    var valores = Array.isArray(opts.value) ? opts.value.slice() : [];
    var cat = opts.catalog;
    host.innerHTML = '<button type="button" class="combo-btn" aria-haspopup="listbox" aria-expanded="false">' +
      '<span class="value"></span>' + icon('i-chev') + '</button>';
    var btn = host.firstChild, label = btn.firstChild;

    function fuente() {
      return opts.items ? opts.items : state.cat[cat];
    }
    function tieneVal(v) { return valores.some(function (x) { return String(x) === String(v); }); }
    function nombreDeItem(v) {
      if (!opts.items) return state.byId[cat][v] ? state.byId[cat][v].nombre : '';
      var it = opts.items.filter(function (x) { return String(x.id) === String(v); })[0];
      return it ? it.nombre : String(v);
    }

    function pintar() {
      var nombres = valores.map(nombreDeItem).filter(Boolean);
      if (!nombres.length) {
        label.textContent = opts.emptyLabel || 'Todos';
        label.classList.toggle('placeholder', !opts.emptyLabel);
      } else if (nombres.length === 1) {
        label.textContent = nombres[0];
        label.classList.remove('placeholder');
      } else {
        label.textContent = nombres.length + ' seleccionados';
        label.classList.remove('placeholder');
      }
      btn.title = nombres.join(', ');
    }
    function abrir() {
      if (popAbierto && popAbierto.pop._host === host) return;
      var pop = document.createElement('div');
      pop._host = host;
      pop.className = 'pop';
      pop.innerHTML = '<div class="pop-search"><input class="field" placeholder="Buscar…" aria-label="Buscar" autocomplete="off" spellcheck="false" /></div>' +
        '<ul class="pop-list" role="listbox"></ul>' +
        '<div class="pop-foot" hidden><button type="button">' + icon('i-x') + '<span>Limpiar selección</span></button></div>';
      var input = $('input', pop), ul = $('ul', pop), foot = $('.pop-foot', pop);

      function render() {
        var nq = norm(input.value);
        var lista = fuente().filter(function (x) { return (x.activo !== false || opts.includeInactive || tieneVal(x.id)) && (!nq || norm(x.nombre).indexOf(nq) >= 0); });
        ul.innerHTML = lista.length ? lista.map(function (x) {
          var chk = tieneVal(x.id);
          return '<li role="option" data-id="' + esc(x.id) + '" aria-selected="' + chk + '">' +
            '<label style="display:flex;align-items:center;gap:8px;width:100%;cursor:pointer">' +
              '<input type="checkbox"' + (chk ? ' checked' : '') + ' style="accent-color:var(--accent);pointer-events:none" />' +
              '<span>' + resaltar(x.nombre, input.value) + (x.activo !== false ? '' : ' <span class="badge neutral plain">inactivo</span>') + '</span>' +
            '</label></li>';
        }).join('') : '<li class="none">Sin coincidencias</li>';
        foot.hidden = !valores.length;
        if (popAbierto) popAbierto.recolocar();
      }
      ul.addEventListener('mousedown', function (e) { e.preventDefault(); });
      ul.addEventListener('click', function (e) {
        var li = e.target.closest('li[data-id]'); if (!li) return;
        var rawId = li.dataset.id;
        var matchItem = fuente().filter(function (x) { return String(x.id) === rawId; })[0];
        var val = matchItem ? matchItem.id : rawId;
        var idx = valores.findIndex(function (x) { return String(x) === String(val); });
        if (idx >= 0) valores.splice(idx, 1); else valores.push(val);
        pintar(); render();
        if (opts.onChange) opts.onChange(valores.slice());
      });
      $('button', foot).addEventListener('click', function () {
        valores = []; pintar(); render();
        if (opts.onChange) opts.onChange([]);
      });
      input.addEventListener('input', render);
      input.addEventListener('keydown', function (e) {
        if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); cerrarPop(); btn.focus(); }
      });
      abrirPop(btn, pop, { minWidth: 240 }, function () { btn.setAttribute('aria-expanded', 'false'); host.classList.remove('open'); });
      btn.setAttribute('aria-expanded', 'true');
      host.classList.add('open');
      render();
      input.focus();
    }
    btn.addEventListener('click', function () { if (host.classList.contains('open')) cerrarPop(); else abrir(); });
    if (!opts.items) document.addEventListener('catalogos', pintar);
    pintar();
    return {
      get: function () { return valores.slice(); },
      set: function (v) { valores = Array.isArray(v) ? v.slice() : []; pintar(); },
      focus: function () { btn.focus(); },
      el: btn
    };
  }

  /* ---------- 4.2 Fecha: se escribe (dd/mm/aaaa) o se elige en el calendario ---------- */
  // Campo de fecha: se puede escribir (dd/mm/aaaa, con máscara) o elegir en el calendario.
  function DateInput(host, opts) {
    opts = opts || {};
    host.innerHTML = '<input class="field" placeholder="dd/mm/aaaa" inputmode="numeric" maxlength="10" autocomplete="off" />' +
      '<button type="button" class="icon-btn" aria-label="Abrir calendario" title="Abrir calendario">' + icon('i-cal') + '</button>';
    var input = host.firstChild, btn = host.lastChild;
    if (opts.id) input.id = opts.id;

    function mascara(v) {
      v = v.replace(/[^\d\/]/g, '');
      if (v.indexOf('/') < 0) {
        var d = v.slice(0, 8);
        if (d.length > 4) return d.slice(0, 2) + '/' + d.slice(2, 4) + '/' + d.slice(4);
        if (d.length > 2) return d.slice(0, 2) + '/' + d.slice(2);
        return d;
      }
      var p = v.split('/').slice(0, 3);
      if (p.length > 1 && p[0].length === 1) p[0] = '0' + p[0];
      if (p.length > 2 && p[1].length === 1) p[1] = '0' + p[1];
      p[0] = p[0].slice(0, 2); if (p[1] != null) p[1] = p[1].slice(0, 2); if (p[2] != null) p[2] = p[2].slice(0, 4);
      return p.join('/');
    }
    input.addEventListener('input', function (e) {
      if (e.inputType && e.inputType.indexOf('insert') === 0) {
        var nuevo = mascara(input.value);
        if (nuevo !== input.value) input.value = nuevo;
      }
      if (opts.onInput) opts.onInput(get());
    });
    input.addEventListener('blur', function () {
      var v = get();
      if (v && v !== 'invalid') input.value = isoADMY(v);
      if (opts.onChange) opts.onChange(v);
    });
    input.addEventListener('keydown', function (e) {
      if ((e.altKey && e.key === 'ArrowDown') || e.key === 'F4') { e.preventDefault(); abrir(); }
      if (e.key === 'Enter') { var v = get(); if (v && v !== 'invalid') input.value = isoADMY(v); if (opts.onChange) opts.onChange(v); }
    });
    btn.addEventListener('click', function () { if (popAbierto && popAbierto.pop._host === host) cerrarPop(); else abrir(); });

    function get() { return dmyAISO(input.value); }
    function set(iso) { input.value = iso ? isoADMY(iso) : ''; }

    function abrir() {
      var actual = get();
      var base = actual && actual !== 'invalid' ? actual : hoyISO();
      var vy = +base.slice(0, 4), vm = +base.slice(5, 7), foco = base;
      var pop = document.createElement('div');
      pop._host = host;
      pop.className = 'pop cal';
      pop.setAttribute('role', 'dialog');
      pop.setAttribute('aria-label', 'Calendario');
      function render() {
        var min = opts.min ? opts.min() : null, max = opts.max ? opts.max() : null;
        var primero = new Date(Date.UTC(vy, vm - 1, 1)).getUTCDay(); // 0=domingo
        var inicio = (primero + 6) % 7; // semana inicia en lunes
        var diasMes = new Date(Date.UTC(vy, vm, 0)).getUTCDate();
        var hoy = hoyISO(), sel = get();
        var h = '<div class="cal-head"><button type="button" class="icon-btn sm plain" data-nav="-1" aria-label="Mes anterior">' + icon('i-left') + '</button>' +
          '<span class="cal-title">' + MESES[vm - 1] + ' ' + vy + '</span>' +
          '<button type="button" class="icon-btn sm plain" data-nav="1" aria-label="Mes siguiente">' + icon('i-right') + '</button></div><div class="cal-grid">';
        ['L', 'M', 'M', 'J', 'V', 'S', 'D'].forEach(function (d) { h += '<span class="dow">' + d + '</span>'; });
        for (var i = 0; i < 42; i++) {
          var dt = new Date(Date.UTC(vy, vm - 1, 1 - inicio + i));
          var iso = aISO(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
          var cls = [];
          if (dt.getUTCMonth() !== vm - 1) cls.push('out');
          if (iso === hoy) cls.push('today');
          if (iso === sel) cls.push('sel');
          var dis = (min && iso < min) || (max && iso > max);
          h += '<button type="button" data-d="' + iso + '" class="' + cls.join(' ') + '"' + (dis ? ' disabled' : '') +
            ' tabindex="' + (iso === foco ? '0' : '-1') + '" aria-label="' + dt.getUTCDate() + ' de ' + MESES[dt.getUTCMonth()] + '">' + dt.getUTCDate() + '</button>';
          if (i >= 34 && i % 7 === 6 && 1 - inicio + i >= diasMes) break;
        }
        h += '</div><div class="cal-foot"><button type="button" class="btn-ghost btn-sm" data-hoy' + ((max && hoy > max) || (min && hoy < min) ? ' disabled' : '') + '>Hoy</button>' +
          (opts.clearable !== false ? '<button type="button" class="btn-ghost btn-sm" data-borrar>Borrar</button>' : '') + '</div>';
        pop.innerHTML = h;
        if (popAbierto) popAbierto.recolocar();
      }
      function elegir(iso) {
        input.value = iso ? isoADMY(iso) : '';
        cerrarPop(); input.focus();
        if (opts.onChange) opts.onChange(get());
      }
      pop.addEventListener('mousedown', function (e) { e.preventDefault(); });
      pop.addEventListener('click', function (e) {
        var b = e.target.closest('button'); if (!b || b.disabled) return;
        if (b.dataset.nav) { vm += +b.dataset.nav; if (vm < 1) { vm = 12; vy--; } if (vm > 12) { vm = 1; vy++; } render(); }
        else if (b.dataset.d) elegir(b.dataset.d);
        else if (b.hasAttribute('data-hoy')) elegir(hoyISO());
        else if (b.hasAttribute('data-borrar')) elegir(null);
      });
      pop.addEventListener('keydown', function (e) {
        var mov = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -7, ArrowDown: 7 }[e.key];
        if (mov) {
          e.preventDefault();
          var p = foco.split('-'), dt = new Date(Date.UTC(+p[0], p[1] - 1, +p[2] + mov));
          foco = aISO(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
          vy = dt.getUTCFullYear(); vm = dt.getUTCMonth() + 1; render();
          var b = $('[data-d="' + foco + '"]', pop); if (b) b.focus();
        } else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); cerrarPop(); input.focus(); }
      });
      abrirPop(host, pop, { width: 288, alignRight: true });
      render();
      var b = $('[data-d="' + foco + '"]', pop) || $('button.sel', pop);
      if (b) b.focus();
    }
    if (opts.value) set(opts.value);
    return { get: get, set: set, input: input, focus: function () { input.focus(); } };
  }

  /* ---------- 4.3 Autocompletado tipo Excel (tipo de servicio) ----------
     Mientras escribes, el resto de la palabra aparece seleccionado dentro del
     mismo campo. Enter o Tab lo aceptan; seguir escribiendo lo reemplaza. */
  // Autocompletado tipo Excel: mientras se escribe, el resto de la palabra aparece seleccionado y Enter/Tab lo acepta.
  function AutoExcel(input, opts) {
    var items = opts.items; // función → [{id, nombre}]
    var wrap = input.parentNode;
    var abierto = null;

    function coincidencias(txt) {
      var n = norm(txt);
      if (!n) return items();
      var empieza = [], contiene = [];
      items().forEach(function (x) {
        var nx = norm(x.nombre);
        if (nx.indexOf(n) === 0) empieza.push(x); else if (nx.indexOf(n) > 0) contiene.push(x);
      });
      return empieza.concat(contiene);
    }
    function exacto(txt) { var n = norm(txt); return items().filter(function (x) { return norm(x.nombre) === n; })[0] || null; }

    function lista(txt) {
      var ms = coincidencias(txt).slice(0, 8);
      if (!ms.length) { cerrar(); return; }
      if (!abierto) {
        var pop = document.createElement('div');
        pop.className = 'pop ac';
        pop._host = wrap;
        pop.innerHTML = '<ul class="pop-list" role="listbox"></ul>';
        pop.addEventListener('mousedown', function (e) { e.preventDefault(); });
        pop.addEventListener('click', function (e) {
          var li = e.target.closest('li[data-id]'); if (!li) return;
          aceptar(items().filter(function (x) { return String(x.id) === li.dataset.id; })[0]);
        });
        abierto = abrirPop(input, pop, {}, function () { abierto = null; });
      }
      $('ul', abierto.pop).innerHTML = ms.map(function (x, i) {
        return '<li role="option" data-id="' + x.id + '" class="' + (i === 0 ? 'active' : '') + '">' + resaltar(x.nombre, txt) + '</li>';
      }).join('');
      abierto.recolocar();
    }
    function cerrar() { if (abierto && popAbierto && popAbierto.pop === abierto.pop) cerrarPop(); abierto = null; }

    function aceptar(x) {
      if (!x) return;
      input.value = x.nombre;
      input.setSelectionRange(x.nombre.length, x.nombre.length);
      cerrar();
      if (opts.onCommit) opts.onCommit(x);
    }

    input.addEventListener('input', function (e) {
      var escrito = input.value;
      if (opts.onType) opts.onType();
      // Excel solo completa cuando se agrega texto al final (no al borrar)
      if (!e.inputType || e.inputType.indexOf('insert') !== 0 || input.selectionStart !== escrito.length) { lista(escrito); return; }
      var n = norm(escrito);
      if (!n) { lista(''); return; }
      var m = items().filter(function (x) { return norm(x.nombre).indexOf(n) === 0; })[0];
      if (m && m.nombre.length > escrito.length) {
        input.value = escrito + m.nombre.slice(escrito.length);
        input.setSelectionRange(escrito.length, input.value.length);
      }
      lista(escrito);
    });
    input.addEventListener('keydown', function (e) {
      var hayCompletado = input.selectionStart !== input.selectionEnd && input.selectionEnd === input.value.length;
      if (e.key === 'Enter') {
        e.preventDefault();
        var liAct = abierto ? $('li.active', abierto.pop) : null;
        var x = exacto(input.value) || (liAct && limpiar(input.value) ? items().filter(function (i) { return String(i.id) === liAct.dataset.id; })[0] : null);
        if (x) aceptar(x); else if (opts.onUnknown) { cerrar(); opts.onUnknown(limpiar(input.value)); }
      } else if (e.key === 'Tab') {
        var x2 = exacto(input.value);
        if (x2) aceptar(x2); else cerrar();
      } else if (e.key === 'Escape') {
        if (hayCompletado) { e.preventDefault(); e.stopPropagation(); input.value = input.value.slice(0, input.selectionStart); }
        else if (abierto) { e.preventDefault(); e.stopPropagation(); }
        cerrar();
      } else if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && abierto) {
        e.preventDefault();
        var lis = $$('li', abierto.pop), i = lis.findIndex(function (l) { return l.classList.contains('active'); });
        i = Math.max(0, Math.min(lis.length - 1, i + (e.key === 'ArrowDown' ? 1 : -1)));
        lis.forEach(function (l, k) { l.classList.toggle('active', k === i); });
        var it = items().filter(function (x) { return String(x.id) === lis[i].dataset.id; })[0];
        if (it) { input.value = it.nombre; input.setSelectionRange(it.nombre.length, it.nombre.length); }
      }
    });
    input.addEventListener('focus', function () { if (!input.value) lista(''); });
    input.addEventListener('blur', function () {
      setTimeout(function () {
        if (document.activeElement === input) return; // regresó al campo: no tocar lo que escribe
        if (document.activeElement && abierto && abierto.pop.contains(document.activeElement)) return;
        cerrar();
        var x = exacto(input.value);
        if (x) { if (input.value !== x.nombre) input.value = x.nombre; if (opts.onCommit) opts.onCommit(x); }
        else if (opts.onBlurUnknown) opts.onBlurUnknown(limpiar(input.value));
      }, 0);
    });
    return { valor: function () { return exacto(input.value); } };
  }

  /* =========================================================================
     4.4 COPIAR PARA CORREO
     Copia CONTRARRECIBO · NUR · CPT · DESCRIPCION · TIPO DE SERVICIO como
     tablita: al pegar en Outlook sale como tabla, y al pegar en Excel cada
     dato cae en su celda (el NUR se queda como texto).
     ========================================================================= */
  var COPIA_ENC = ['ID TICKET', 'CONTRARRECIBO', 'NUR', 'CPT', 'DESCRIPCION', 'TIPO DE SERVICIO'];
  // Los 6 datos que se copian para el correo: ID Ticket, contrarrecibo, NUR, CPT, descripción y tipo de servicio.
  function copiaValores(r) { return [r.id_ticket || '', r.contrarrecibo || '', r.nur || '', r.cpt || '', r.descripcion || '', r.tipo_servicio || '']; }
  var COPIA_LEYENDA = 'Por favor, una vez que cuenten con los agregados cargados, les agradecemos reasignarnos los tickets correspondientes. ¡Muchas gracias!';
  // Armo la tablita en HTML (para Outlook) y en texto separado por tabuladores (para Excel).
  function tablaCorreo(rows) {
    var th = 'style="border:1px solid #808080;padding:3px 8px;background:#D9E1F2;font-weight:bold;text-align:left;white-space:nowrap"';
    var td = 'style="border:1px solid #808080;padding:3px 8px;mso-number-format:\'\\@\';white-space:nowrap"';
    var html = '<table style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt">' +
      '<tr>' + COPIA_ENC.map(function (h) { return '<th ' + th + '>' + esc(h) + '</th>'; }).join('') + '</tr>' +
      rows.map(function (r) { return '<tr>' + copiaValores(r).map(function (v) { return '<td ' + td + '>' + esc(v) + '</td>'; }).join('') + '</tr>'; }).join('') +
      '</table>' +
      '<p style="font-family:Calibri,Arial,sans-serif;font-size:11pt;margin-top:10px">' + esc(COPIA_LEYENDA) + '</p>';
    var texto = COPIA_ENC.join('\t') + '\n' + rows.map(function (r) { return copiaValores(r).join('\t'); }).join('\n') + '\n\n' + COPIA_LEYENDA;
    return { html: html, texto: texto };
  }
  // Copio al portapapeles en los dos formatos; si el navegador no deja, uso el método alterno.
  async function alPortapapeles(html, texto) {
    try {
      if (navigator.clipboard && window.ClipboardItem) {
        await navigator.clipboard.write([new ClipboardItem({
          'text/html': new Blob([html], { type: 'text/html' }),
          'text/plain': new Blob([texto], { type: 'text/plain' })
        })]);
        return true;
      }
    } catch (e) { /* se intenta el método alterno */ }
    var div = document.createElement('div');
    div.contentEditable = 'true';
    div.style.cssText = 'position:fixed;left:-9999px;top:0;opacity:0';
    div.innerHTML = html;
    capaPara(document.activeElement || document.body).appendChild(div);
    var rango = document.createRange(); rango.selectNodeContents(div);
    var sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(rango);
    var ok = false;
    try { ok = document.execCommand('copy'); } catch (e2) { ok = false; }
    sel.removeAllRanges(); div.remove();
    return ok;
  }
  // Botón "Copiar para correo": copia la tablita y avisa.
  async function copiarParaCorreo(rows) {
    if (!rows.length) return;
    var t = tablaCorreo(rows);
    var ok = await alPortapapeles(t.html, t.texto);
    if (ok) toast('ok', rows.length === 1 ? 'Copiado para correo' : rows.length + ' registros copiados para correo', 'Pega con Ctrl + V en tu correo o en Excel.');
    else toast('bad', 'No se pudo copiar', 'Tu navegador bloqueó el portapapeles. Inténtalo de nuevo.');
  }

  // Ícono y estilos de esta función (agregados desde aquí para no tocar otros archivos)
  (function () {
    var NS = 'http://www.w3.org/2000/svg', defs = document.querySelector('svg defs');
    if (defs && !document.getElementById('i-copy')) {
      var sym = document.createElementNS(NS, 'symbol');
      sym.setAttribute('id', 'i-copy'); sym.setAttribute('viewBox', '0 0 24 24'); sym.setAttribute('fill', 'none');
      sym.setAttribute('stroke', 'currentColor'); sym.setAttribute('stroke-width', '2'); sym.setAttribute('stroke-linecap', 'round'); sym.setAttribute('stroke-linejoin', 'round');
      var r1 = document.createElementNS(NS, 'rect'); r1.setAttribute('x', '8.5'); r1.setAttribute('y', '8.5'); r1.setAttribute('width', '12'); r1.setAttribute('height', '12'); r1.setAttribute('rx', '2.5');
      var p1 = document.createElementNS(NS, 'path'); p1.setAttribute('d', 'M15.5 8.5V5.5a2 2 0 0 0-2-2h-8a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h3');
      sym.appendChild(r1); sym.appendChild(p1); defs.appendChild(sym);
    }
    var st = document.createElement('style');
    st.textContent =
      '.grid .c-sel{width:36px;padding-left:14px;padding-right:4px}' +
      '.grid .c-sel input{width:16px;height:16px;margin:2px 0 0;accent-color:var(--accent);cursor:pointer}' +
      '.grid tr.is-selected td{background:var(--accent-soft)}' +
      '.grid tr.is-selected td.c-actions{background:color-mix(in srgb,var(--card-solid) 80%,var(--accent))}' +
      '.sel-bar{display:inline-flex;align-items:center;gap:6px;padding:3px 4px 3px 12px;border-radius:12px;background:var(--accent-soft);color:var(--accent-ink);font-size:12.5px;font-weight:650}' +
      '.sel-bar .btn-primary{min-height:30px;padding:5px 11px;font-size:12.5px;border-radius:9px}' +
      '.sesion{margin-top:18px;border:1px dashed var(--line-strong);border-radius:var(--r-md);padding:14px 16px}' +
      '.sesion-head{display:flex;align-items:center;gap:10px;flex-wrap:wrap}' +
      '.sesion-head b{font-size:13.5px}' +
      '.sesion table{width:100%;margin-top:10px;border-collapse:collapse;font-size:12.5px}' +
      '.sesion th{text-align:left;font-size:11px;color:var(--muted);padding:5px 8px;border-bottom:1px solid var(--line)}' +
      '.sesion td{padding:6px 8px;border-bottom:1px solid var(--line);font-variant-numeric:tabular-nums}' +
      '.sesion tr:last-child td{border-bottom:0}' +
      '.form-grid .col-5{grid-column:span 5}' +
      '@media (max-width:900px){.form-grid .col-5{grid-column:span 6}}' +
      '.opciones-cpt{display:flex;flex-wrap:wrap;gap:8px;align-items:center}' +
      '.opciones-cpt button{padding:7px 12px;border-radius:10px;border:1px solid var(--accent-hi);background:var(--accent-soft);color:var(--accent-ink);font-size:12.5px;font-weight:600;text-align:left}' +
      '.opciones-cpt button:hover{background:var(--accent);color:#fff}' +
      '.campo-auto .field{background:var(--hover);cursor:default;border-style:dashed}' +
      '.campo-auto .field:focus{box-shadow:none;border-color:var(--field-line)}' +
      '.auto-tag{margin-left:auto;font-size:10px;font-weight:700;letter-spacing:.04em;text-transform:uppercase;padding:1px 7px;border-radius:99px;background:var(--accent-soft);color:var(--accent-ink)}';
    document.head.appendChild(st);
  })();

  /* =========================================================================
     5. FORMULARIO DE AGREGADO (alta y edición)
     ========================================================================= */
  // Formulario de agregado. Lo uso igual para "Nuevo agregado" y para "Editar". Valida que nada obligatorio quede en blanco.
  function Formulario(contenedor, cfg) {
    var modo = cfg.modo; // 'nuevo' | 'editar'
    var reg = cfg.registro || null; // fila de v_agregados al editar
    contenedor.innerHTML = '';
    var form = $('#tpl-form').content.firstElementChild.cloneNode(true);
    var modoCat = state.catalogoCPT;
    if (modoCat) {
      var w = function (n) { return $('[data-wrap="' + n + '"]', form); };
      var col = function (el, n) { el.className = el.className.replace(/\bcol-\d+\b/, 'col-' + n); };
      // Tipo y descripción pasan junto al CPT; solicitante y contrarrecibo ocupan el espacio que dejó el tipo
      w('cpt').after(w('tipo_servicio_id'));
      w('tipo_servicio_id').after(w('descripcion'));
      col(w('solicitante_id'), 6); col(w('contrarrecibo'), 6);
      col(w('nur'), 2); col(w('cpt'), 2); col(w('tipo_servicio_id'), 3); col(w('descripcion'), 5);
      ['tipo_servicio_id', 'descripcion'].forEach(function (n) {
        var box = w(n), inp = $('input', box), lbl = $('.label', box);
        box.classList.add('campo-auto');
        inp.readOnly = true; inp.tabIndex = -1; inp.removeAttribute('maxlength');
        inp.placeholder = 'Se llena con el CPT';
        if (lbl) lbl.insertAdjacentHTML('beforeend', '<span class="auto-tag">Automático</span>');
      });
      $('[data-f="cpt"]', form).placeholder = 'Escribe el CPT';
    }
    contenedor.appendChild(form);
    var uid = 'f' + Math.random().toString(36).slice(2, 8);
    function campo(n) { return $('[data-f="' + n + '"]', form); }
    function wrap(n) { return $('[data-wrap="' + n + '"]', form); }
    // Etiquetas accesibles
    $$('[data-wrap]', form).forEach(function (w) {
      var lbl = $('.label', w), f = $('input,select,textarea', w);
      if (lbl && f && f.tagName !== 'BUTTON') { f.id = uid + '-' + w.dataset.wrap; lbl.setAttribute('for', f.id); }
    });

    var original = reg ? {
      contrarrecibo: reg.contrarrecibo || '', nur: reg.nur || '', origen: reg.origen
    } : null;
    var tocado = {};
    var intentoGuardar = false;

    // --- Año surtido
    var selAnio = campo('anio_surtido');
    // Lleno el desplegable de año surtido desde 2025 hasta el año actual (en nuevo empieza vacío para obligar a elegirlo).
    function pintarAnios() {
      var v = selAnio.value || (reg ? reg.anio_surtido : '');
      var anios = state.anios.slice();
      for (var y = 2025; y <= anioActual(); y++) {
        if (anios.indexOf(y) < 0) anios.push(y);
      }
      if (reg && anios.indexOf(reg.anio_surtido) < 0) anios.push(reg.anio_surtido);
      var opts = (modo === 'nuevo' ? '<option value="">-- Elige año --</option>' : '') +
        anios.sort(function (a, b) { return b - a; }).map(function (a) { return '<option value="' + a + '">' + a + '</option>'; }).join('');
      selAnio.innerHTML = opts;
      selAnio.value = v ? String(v) : '';
    }
    pintarAnios();

    // --- Mes surtido (únicamente visible para Farmacia / Medicamento Costo Fijo)
    var selMesForm = campo('mes_surtido');
    if (selMesForm) {
      selMesForm.innerHTML = '<option value="">—</option>' + MESES.map(function (m, i) {
        return '<option value="' + (i + 1) + '">' + nombreMes(i + 1) + '</option>';
      }).join('');
      selMesForm.value = reg && reg.mes_surtido ? String(reg.mes_surtido) : '';
    }
    function actualizarMesVisibilidad() {
      var wMes = wrap('mes_surtido');
      if (!wMes) return;
      var mostrar = esTipoFarmacia(inTipo ? inTipo.value : '');
      wMes.hidden = !mostrar;
      if (!mostrar && selMesForm) selMesForm.value = '';
    }

    // --- Listas seleccionables
    var combos = {};
    var comboKeys = modo === 'nuevo' ? ['cliente_id', 'proveedor_id'] : ['cliente_id', 'proveedor_id', 'solicitante_id'];
    comboKeys.forEach(function (k) {
      var host = campo(k);
      combos[k] = Combo(host, {
        catalog: host.dataset.catalog, allowAdd: true, value: reg ? reg[k] : null,
        onChange: function () { tocado[k] = true; validar(); }
      });
      $('.label', wrap(k)).addEventListener('click', function () { combos[k].focus(); });
    });
    if (modo === 'nuevo') {
      var wSol = wrap('solicitante_id'), lblSol = $('.label', wSol), hostSol = campo('solicitante_id');
      wSol.classList.add('campo-auto');
      if (lblSol) lblSol.insertAdjacentHTML('beforeend', '<span class="auto-tag">Usuario actual</span>');
      var inpSol = document.createElement('input');
      inpSol.className = 'field'; inpSol.readOnly = true; inpSol.tabIndex = -1;
      inpSol.value = nombreUsuarioActual();
      hostSol.replaceWith(inpSol);
    }

    // --- Tipo de servicio (autocompletado tipo Excel)
    var inTipo = campo('tipo_servicio');
    var tipoId = reg ? reg.tipo_servicio_id : null;
    if (reg) inTipo.value = nombreDe('tipos_servicio', tipoId);
    actualizarMesVisibilidad();
    inTipo.addEventListener('input', actualizarMesVisibilidad);
    var acHint = $('.ac-hint', wrap('tipo_servicio_id')) || document.createElement('p');
    var acHintTxt = acHint.innerHTML;
    // Aviso cuando el tipo escrito no existe y ofrezco darlo de alta (modo sin catálogo).
    function tipoDesconocido(txt) {
      if (!txt) { acHint.innerHTML = acHintTxt; return; }
      acHint.innerHTML = '“' + esc(txt.toUpperCase()) + '” no está en el catálogo. <button type="button" class="linkish">Dar de alta</button>';
      $('button', acHint).onclick = async function () {
        var par = similaresCatalogo('tipos_servicio', txt).filter(function (x) { return norm(x.nombre) !== norm(txt); });
        var msg = par.length
          ? '<div class="notice warn">' + icon('i-alert') + '<span>Ya existen tipos similares: <b>' + par.slice(0, 5).map(function (x) { return esc(x.nombre); }).join('</b>, <b>') + '</b>.</span></div>'
          : '<p class="card-hint">Se agregará al catálogo de tipos de servicio.</p>';
        var ok = await confirmar('¿Autorizar alta de “' + txt.toUpperCase() + '”?', msg, 'Autorizar y dar de alta');
        if (!ok) return;
        try { var n = await altaCatalogo('tipos_servicio', txt); inTipo.value = n.nombre; tipoId = n.id; acHint.innerHTML = acHintTxt; validar(); }
        catch (e) { toast('bad', 'No se pudo dar de alta', mensajeError(e)); }
      };
    }
    AutoExcel(inTipo, {
      items: function () { return state.cat.tipos_servicio.filter(function (x) { return x.activo || x.id === tipoId; }); },
      onType: function () { if (inTipo.readOnly) return; tipoId = null; acHint.innerHTML = acHintTxt; actualizarMesVisibilidad(); },
      onCommit: function (x) { if (inTipo.readOnly) return; tipoId = x.id; tocado.tipo_servicio_id = true; acHint.innerHTML = acHintTxt; actualizarMesVisibilidad(); validar(); },
      onUnknown: function (txt) { if (inTipo.readOnly) return; tocado.tipo_servicio_id = true; tipoDesconocido(txt); actualizarMesVisibilidad(); validar(); },
      onBlurUnknown: function (txt) { if (inTipo.readOnly) return; tocado.tipo_servicio_id = true; tipoDesconocido(txt); actualizarMesVisibilidad(); validar(); }
    });

    // --- Textos
    var inContra = campo('contrarrecibo'), inNur = campo('nur'), inCpt = campo('cpt'), inDesc = campo('descripcion'), inNotas = campo('notas'), inTicket = campo('id_ticket');
    if (reg) {
      inContra.value = reg.contrarrecibo || ''; inNur.value = reg.nur || ''; inCpt.value = reg.cpt || '';
      inDesc.value = reg.descripcion || ''; inNotas.value = reg.notas || '';
      if (inTicket) inTicket.value = reg.id_ticket || '';
    }
    // Dejo escribir solo números (NUR y contrarrecibo).
    function soloDigitos(inp) {
      inp.addEventListener('input', function () {
        var p = inp.selectionStart, v = inp.value, d = v.replace(/\D/g, '');
        if (d !== v) { inp.value = d; inp.setSelectionRange(Math.max(0, p - (v.length - d.length)), Math.max(0, p - (v.length - d.length))); }
      });
    }
    // En registros migrados con NUR dañado, no forzamos dígitos hasta que lo cambien
    soloDigitos(inContra);
    if (!(reg && /[^\d]/.test(reg.nur || ''))) soloDigitos(inNur);
    // Paso a mayúsculas mientras se escribe (CPT y descripción).
    function mayus(inp) {
      inp.addEventListener('input', function () {
        var p = inp.selectionStart, e2 = inp.selectionEnd, u = inp.value.toUpperCase();
        if (u !== inp.value) { inp.value = u; inp.setSelectionRange(p, e2); }
      });
    }
    mayus(inCpt); mayus(inDesc);
    if (inTicket) mayus(inTicket);
    [inContra, inNur, inCpt, inDesc, inNotas, inTicket].filter(Boolean).forEach(function (inp) {
      inp.addEventListener('input', function () { if (intentoGuardar) validar(); actualizarVivo(); });
      // Un campo vacío solo se marca en rojo al intentar guardar (así no se mueve la pantalla al pasar por él)
      inp.addEventListener('blur', function () { if (limpiar(inp.value)) tocado[inp.dataset.f] = true; validar(); });
    });

    // --- Fechas
    var fSol = DateInput(campo('fecha_solicitud'), {
      value: reg ? reg.fecha_solicitud : (cfg.fechaInicial || hoyISO()), clearable: false,
      max: hoyISO, onChange: function () { tocado.fecha_solicitud = true; validar(); actualizarVivo(); }, onInput: function () { actualizarVivo(); }
    });
    var fCar = DateInput(campo('fecha_carga'), {
      value: reg ? reg.fecha_carga : null,
      min: function () { var s = fSol.get(); return s && s !== 'invalid' ? s : null; }, max: hoyISO,
      onChange: function () { tocado.fecha_carga = true; sincronizarEstatus(); validar(); actualizarVivo(); },
      onInput: function () { sincronizarEstatus(); actualizarVivo(); }
    });
    $('.label', wrap('fecha_solicitud')).setAttribute('for', fSol.input.id = uid + '-fsol');
    $('.label', wrap('fecha_carga')).setAttribute('for', fCar.input.id = uid + '-fcar');

    // --- Estatus: al poner fecha de carga queda CARGADO (como en la base)
    var selEst = campo('estatus');
    var estatusPrevio = reg && reg.estatus !== ESTATUS.CARG ? reg.estatus : ESTATUS.PEND;
    selEst.value = reg ? reg.estatus : ESTATUS.PEND;
    // Si hay fecha de carga, el estatus queda CARGADO y bloqueado (igual que el trigger de la base).
    function sincronizarEstatus() {
      var fc = fCar.get();
      if (fc && fc !== 'invalid') {
        if (selEst.value !== ESTATUS.CARG) estatusPrevio = selEst.value;
        selEst.value = ESTATUS.CARG; selEst.disabled = true;
      } else {
        selEst.disabled = false;
        if (selEst.value === ESTATUS.CARG) {
          // Registros migrados que ya venían CARGADO sin fecha se respetan
          selEst.value = (reg && reg.estatus === ESTATUS.CARG && !reg.fecha_carga && !tocado.fecha_carga) ? ESTATUS.CARG : estatusPrevio;
        }
        selEst.querySelector('option[value="CARGADO"]').disabled = !(reg && reg.estatus === ESTATUS.CARG && !reg.fecha_carga);
      }
    }
    selEst.addEventListener('change', function () { estatusPrevio = selEst.value; actualizarVivo(); });
    sincronizarEstatus();

    // --- Estado en vivo
    var vivo = $('[data-live]', form);
    // Muestro en vivo cómo quedará el registro (estatus y días).
    function actualizarVivo() {
      var fs = fSol.get(), fc = fCar.get();
      var e = estatusOps(fs && fs !== 'invalid' ? fs : null, selEst.value, fc && fc !== 'invalid' ? fc : null);
      vivo.innerHTML = '<span>Quedará como</span>' + badgeEstatus(selEst.value) + badgeOps(e.ops, null) +
        (e.dias != null ? '<span class="muted">' + e.dias + (e.dias === 1 ? ' día' : ' días') + ' desde la solicitud' +
          (e.ops === OPS.TIEMPO ? ' · pasa a “cambio de estatus” después de ' + DIAS_LIMITE + ' días' : '') + '</span>' : '');
    }
    actualizarVivo();

    // --- Revisión (registros migrados con observaciones)
    var revBox = $('[data-revision]', form), chkRev = null;
    if (reg && reg.requiere_revision) {
      revBox.hidden = false;
      revBox.innerHTML = '<div class="notice warn">' + icon('i-alert') + '<div><b>Este registro requiere revisión.</b> ' + esc(reg.motivo_revision || '') +
        '<label class="row mt-8" style="font-weight:600"><input type="checkbox" data-rev style="accent-color:var(--accent)"> Ya lo revisé, quitar la marca</label></div></div>';
      chkRev = $('[data-rev]', revBox);
    }

    // --- NUR repetido (aviso, no bloquea: hay repetidos legítimos)
    var nurAviso = null;
    var revisarNur = debounce(async function () {
      var v = limpiar(inNur.value);
      quitarNota('nur');
      nurAviso = null;
      if (!v || (reg && v === reg.nur)) return;
      var r = await sb.from('v_agregados').select('id,cliente,proveedor,cpt,descripcion,fecha_solicitud,estatus').eq('nur', v).eq('eliminado', false).limit(5);
      if (r.error || !r.data.length) return;
      var otros = r.data.filter(function (x) { return !reg || x.id !== reg.id; });
      if (!otros.length) return;
      nurAviso = otros;
      nota('nur', 'warn', 'Este NUR ya está registrado ' + otros.length + (otros.length === 1 ? ' vez' : ' veces') + ': ' +
        otros.slice(0, 2).map(function (x) { return esc(x.cpt + ' · ' + x.descripcion + ' (' + isoADMY(x.fecha_solicitud) + ')'); }).join('; ') +
        '. <button type="button" class="linkish" data-ver-nur>Ver información</button>');
      var btnVer = $('[data-ver-nur]', wrap('nur'));
      if (btnVer) btnVer.addEventListener('click', function () { verInfoNur(v); });
    }, 350);
    inNur.addEventListener('input', revisarNur);

    // --- CPT: sugiere la descripción usada antes con ese CPT
    var revisarCpt = debounce(async function () {
      var v = limpiar(inCpt.value);
      quitarNota('cpt');
      if (!v) return;
      var r = await sb.from('agregados').select('descripcion').eq('cpt', v).order('created_at', { ascending: false }).limit(1);
      if (r.error || !r.data.length) return;
      var d = r.data[0].descripcion;
      if (!limpiar(inDesc.value)) {
        inDesc.value = d; validar();
        nota('cpt', 'info', 'Descripción tomada de un registro anterior con este CPT.');
      } else if (norm(inDesc.value) !== norm(d)) {
        nota('cpt', 'info', 'Antes se usó: “' + esc(d) + '”. <button type="button" class="linkish" data-usar>Usar esta</button>');
        var b = $('[data-usar]', wrap('cpt'));
        if (b) b.onclick = function () { inDesc.value = d; quitarNota('cpt'); validar(); };
      }
    }, 400);
    if (!modoCat) inCpt.addEventListener('input', revisarCpt);

    // CPT → tipo de servicio y descripción desde el catálogo de procedimientos
    var cpt = {
      resuelto: reg ? limpiar(reg.cpt).toUpperCase() : '', // CPT con el que están llenos tipo/descripción
      error: null, pedido: 0, promesa: null, opciones: null
    };
    // Escapo % y _ para buscar el CPT exacto en el catálogo.
    function escLike(v) { return v.replace(/[\\%_]/g, function (c) { return '\\' + c; }); }
    // Bloquea o desbloquea tipo y descripción (para CPT fuera de catálogo como Farmacia).
    function bloquearAuto(on) {
      if (!modoCat) return;
      ['tipo_servicio_id', 'descripcion'].forEach(function (n) {
        var box = wrap(n), inp = $('input', box), tag = $('.auto-tag', box);
        box.classList.toggle('campo-auto', on);
        inp.readOnly = on;
        inp.tabIndex = on ? -1 : 0;
        if (tag) tag.hidden = !on;
      });
      if (on) {
        inTipo.placeholder = 'Se llena con el CPT';
        inDesc.placeholder = 'Se llena con el CPT';
        inDesc.removeAttribute('maxlength');
      } else {
        inTipo.placeholder = 'Escribe (ej. MEDICAMENTO COSTO FIJO) y Enter';
        inDesc.placeholder = 'Descripción del medicamento o servicio';
        inDesc.maxLength = 400;
      }
      var hintT = $('.ac-hint', wrap('tipo_servicio_id'));
      if (hintT) hintT.hidden = on;
    }
    if (modoCat) bloquearAuto(true);

    // Limpio tipo y descripción automáticos.
    function vaciarAuto() { tipoId = null; inTipo.value = ''; inDesc.value = ''; bloquearAuto(true); actualizarMesVisibilidad(); }
    // Lleno tipo y descripción con lo que regresó el catálogo (y doy de alta el tipo si no existía).
    async function aplicarFila(f, origen) {
      bloquearAuto(true);
      inDesc.value = limpiar(f.descripcion).toUpperCase();
      var nombreTipo = limpiar(f.tipo_servicio).toUpperCase();
      var t = state.cat.tipos_servicio.filter(function (x) { return norm(x.nombre) === norm(nombreTipo); })[0];
      if (!t || !t.activo) {
        try { t = await altaCatalogo('tipos_servicio', nombreTipo); }
        catch (e) { cpt.error = 'No se pudo registrar el tipo “' + nombreTipo + '”: ' + mensajeError(e); vaciarAuto(); return; }
      }
      tipoId = t.id; inTipo.value = t.nombre;
      actualizarMesVisibilidad();
      quitarNota('cpt');
      if (origen === 'historial') nota('cpt', 'warn', 'No está en el catálogo; se usaron los datos de un registro anterior con este CPT.');
    }
    // Busco el CPT en catalogo_procedimientos (solo Habilitados). Si no está, uso un registro anterior; si no existe, marco error.
    async function resolverCpt() {
      var v = limpiar(inCpt.value).toUpperCase();
      if (v === cpt.resuelto && !cpt.error && !cpt.opciones) return;
      var mio = ++cpt.pedido;
      cpt.error = null; cpt.opciones = null; quitarNota('cpt');
      if (!v) { cpt.resuelto = ''; vaciarAuto(); validar(); return; }
      // Al editar: si regresa a su CPT original, se respetan sus datos de siempre
      if (reg && v === limpiar(reg.cpt).toUpperCase()) {
        tipoId = reg.tipo_servicio_id; inTipo.value = nombreDe('tipos_servicio', reg.tipo_servicio_id); inDesc.value = reg.descripcion || '';
        cpt.resuelto = v; validar(); return;
      }
      vaciarAuto();
      nota('cpt', 'info', '<span class="spinner" style="width:11px;height:11px;display:inline-block;vertical-align:-1px;margin-right:6px"></span>Buscando en el catálogo…');
      var r = await sb.from('catalogo_procedimientos').select('cpt,descripcion,tipo_servicio,status').ilike('cpt', escLike(v)).limit(20);
      if (mio !== cpt.pedido) return;
      quitarNota('cpt');
      if (r.error) { cpt.error = 'No se pudo consultar el catálogo: ' + mensajeError(r.error); tocado.cpt = true; validar(); return; }
      var hab = r.data.filter(function (x) { return x.status === 'Habilitado'; });
      var distintas = [];
      hab.forEach(function (x) { if (!distintas.some(function (y) { return norm(y.descripcion) === norm(x.descripcion) && norm(y.tipo_servicio) === norm(x.tipo_servicio); })) distintas.push(x); });
      if (distintas.length === 1) {
        await aplicarFila(distintas[0], 'catalogo');
      } else if (distintas.length > 1) {
        cpt.opciones = distintas;
        cpt.error = 'Elige una de las opciones de abajo.';
        var caja = document.createElement('div');
        caja.className = 'col-12 notice warn'; caja.dataset.opcionesCpt = '1';
        caja.innerHTML = icon('i-alert') + '<div><b>El CPT ' + esc(v) + ' tiene ' + distintas.length + ' opciones en el catálogo.</b> Elige la correcta:' +
          '<div class="opciones-cpt mt-8">' + distintas.map(function (x, i) {
            return '<button type="button" data-opcion="' + i + '">' + esc(limpiar(x.descripcion).toUpperCase()) + ' · ' + esc(x.tipo_servicio) + '</button>';
          }).join('') + '</div></div>';
        wrap('descripcion').after(caja);
        $$('[data-opcion]', caja).forEach(function (b) {
          b.onmousedown = function (ev) { ev.preventDefault(); };
          b.onclick = async function () {
            var f = cpt.opciones[+b.dataset.opcion];
            cpt.opciones = null; cpt.error = null; quitarNota('cpt');
            await aplicarFila(f, 'catalogo'); cpt.resuelto = v; validar();
          };
        });
      } else if (r.data.length) {
        cpt.error = 'Este CPT está deshabilitado en el catálogo de procedimientos.';
      } else {
        // No está en el catálogo: se intenta con un registro anterior
        var h = await sb.from('agregados').select('descripcion,tipo_servicio_id').eq('cpt', v).order('created_at', { ascending: false }).limit(1);
        if (mio !== cpt.pedido) return;
        if (!h.error && h.data.length) {
          await aplicarFila({ descripcion: h.data[0].descripcion, tipo_servicio: nombreDe('tipos_servicio', h.data[0].tipo_servicio_id) }, 'historial');
        } else {
          bloquearAuto(false);
          nota('cpt', 'info', 'No está en el catálogo de CPT (ej. Medicamento Costo Fijo): captura el tipo de servicio y la descripción manualmente.');
        }
      }
      if (mio !== cpt.pedido) return;
      if (!cpt.error) cpt.resuelto = v;
      tocado.cpt = true;
      validar();
    }
    // Lanzo la búsqueda del CPT y guardo la promesa para esperarla al guardar.
    function lanzarCpt() { cpt.promesa = resolverCpt(); return cpt.promesa; }
    if (modoCat) {
      var cptDebounce = debounce(lanzarCpt, 400);
      inCpt.addEventListener('input', function () { cpt.pedido++; cpt.error = null; cpt.opciones = null; vaciarAuto(); quitarNota('cpt'); cptDebounce(); });
      inCpt.addEventListener('blur', function () {
        if (cpt.opciones) return; // está eligiendo una de las opciones
        if (limpiar(inCpt.value).toUpperCase() !== cpt.resuelto || cpt.error) lanzarCpt();
      });
      inCpt.addEventListener('keydown', function (e) { if (e.key === 'Enter') lanzarCpt(); });
    }

    // Pongo una nota pequeña debajo de un campo.
    function nota(campoN, tipo, html) {
      var w = wrap(campoN); quitarNota(campoN);
      var p = document.createElement('p');
      p.className = 'field-note'; p.dataset.nota = '1';
      p.style.color = tipo === 'warn' ? 'var(--warn-ink)' : '';
      p.innerHTML = html;
      w.appendChild(p);
    }
    // Quito la nota de un campo (y la caja de opciones del CPT si la hay).
    function quitarNota(campoN) {
      var n = $('[data-nota]', wrap(campoN)); if (n) n.remove();
      if (campoN === 'cpt') { var o = $('[data-opciones-cpt]', form); if (o) o.remove(); }
    }

    // --- Validación: ningún dato obligatorio en blanco
    // Reviso todos los campos y regreso los errores (nada obligatorio en blanco, fechas válidas, etc.).
    function errores() {
      var e = {};
      var hoy = hoyISO();
      if (!selAnio.value) e.anio_surtido = 'Elige el año.';
      if (!combos.cliente_id.get()) e.cliente_id = 'Elige el cliente.';
      if (!combos.proveedor_id.get()) e.proveedor_id = 'Elige el proveedor.';
      if (combos.solicitante_id && !combos.solicitante_id.get()) e.solicitante_id = 'Elige quién lo solicita.';
      if (!tipoId) e.tipo_servicio_id = (modoCat && inTipo.readOnly) ? 'Se llena al capturar un CPT válido.' : (limpiar(inTipo.value) ? 'Elige un tipo de la lista (o dalo de alta).' : 'Escribe el tipo de servicio.');
      var contra = limpiar(inContra.value);
      var contraOpcional = reg && reg.origen === 'EXCEL_2026' && !original.contrarrecibo;
      if (!contra && !contraOpcional) e.contrarrecibo = 'Escribe el contrarrecibo.';
      else if (contra && !/^\d+$/.test(contra)) e.contrarrecibo = 'Solo números.';
      if (inTicket && !limpiar(inTicket.value) && !(reg && !reg.id_ticket)) e.id_ticket = 'Escribe el ID Ticket.';
      var nur = limpiar(inNur.value);
      if (!nur) e.nur = 'Escribe el NUR.';
      else if (!/^\d+$/.test(nur) && !(reg && nur === original.nur)) e.nur = 'Solo números.';
      if (!limpiar(inCpt.value)) e.cpt = 'Escribe el CPT.';
      else if (modoCat && cpt.error) e.cpt = cpt.error;
      if (!limpiar(inDesc.value)) e.descripcion = (modoCat && inDesc.readOnly) ? 'Se llena al capturar un CPT válido.' : 'Escribe la descripción.';
      var fs = fSol.get();
      if (!fs) e.fecha_solicitud = 'Escribe o elige la fecha.';
      else if (fs === 'invalid') e.fecha_solicitud = 'Fecha no válida. Usa dd/mm/aaaa.';
      else if (fs > hoy) e.fecha_solicitud = 'No puede ser una fecha futura.';
      var fc = fCar.get();
      if (fc === 'invalid') e.fecha_carga = 'Fecha no válida. Usa dd/mm/aaaa.';
      else if (fc && fc > hoy) e.fecha_carga = 'No puede ser una fecha futura.';
      else if (fc && fs && fs !== 'invalid' && fc < fs) e.fecha_carga = 'No puede ser anterior a la fecha de solicitud.';
      return e;
    }
    // Pinto en rojo los campos con error y actualizo el aviso de "Faltan N datos".
    function validar(forzar) {
      var e = errores();
      $$('[data-wrap]', form).forEach(function (w) {
        var k = w.dataset.wrap, msg = e[k];
        var mostrarErr = msg && (forzar || intentoGuardar || tocado[k] || tocado[k.replace('_id', '')]);
        w.classList.toggle('is-invalid', !!mostrarErr);
        var p = $('.field-error', w);
        if (mostrarErr) { if (!p) { p = document.createElement('p'); p.className = 'field-error'; var ref = $('.ac-hint', w); w.insertBefore(p, ref || null); } p.textContent = msg; }
        else if (p) p.remove();
      });
      if (contraNota) contraNota();
      if (intentoGuardar && !forzar) {
        var n = Object.keys(e).length;
        if (!n) errBox.hidden = true;
        else if (!errBox.hidden && /Faltan/.test(errBox.textContent)) $('b', errBox).textContent = 'Faltan ' + n + (n === 1 ? ' dato.' : ' datos.');
      }
      return e;
    }
    var contraNota = null;
    if (reg && reg.origen === 'EXCEL_2026' && !reg.contrarrecibo) {
      contraNota = function () { if (!$('[data-nota]', wrap('contrarrecibo')) && !limpiar(inContra.value)) nota('contrarrecibo', 'info', 'Venía vacío en el Excel; puedes completarlo.'); };
    }
    if (contraNota) contraNota();

    // --- Botones
    var acciones = $('[data-actions]', form), errBox = $('[data-form-error]', form);
    acciones.innerHTML = (modo === 'nuevo'
      ? '<button type="button" class="btn-ghost" data-reset>Limpiar</button><button type="submit" class="btn-primary">' + icon('i-check') + 'Guardar agregado</button>'
      : '<span class="muted grow" style="font-size:12.5px">' + (reg.origen === 'EXCEL_2026' ? 'Migrado del Excel (fila ' + reg.fila_excel + ')' : 'Capturado por ' + esc(reg.created_by || '—')) + ' · última modificación ' + esc(fechaHora(reg.updated_at)) + (reg.updated_by ? ' por ' + esc(reg.updated_by) : '') + '</span>' +
        '<button type="button" class="btn-ghost" data-cancel>Cancelar</button><button type="submit" class="btn-primary">' + icon('i-check') + 'Guardar cambios</button>');

    form.addEventListener('submit', async function (ev) {
      ev.preventDefault();
      if (popAbierto) cerrarPop();
      intentoGuardar = true;
      if (modoCat) {
        if (limpiar(inCpt.value).toUpperCase() !== cpt.resuelto) lanzarCpt();
        if (cpt.promesa) await cpt.promesa;
      }
      // El tipo de servicio se resuelve al salir del campo; si quedó escrito exacto, se toma
      if (!inTipo.readOnly && !tipoId) { var ex = state.cat.tipos_servicio.filter(function (x) { return norm(x.nombre) === norm(inTipo.value); })[0]; if (ex) { tipoId = ex.id; inTipo.value = ex.nombre; } }
      var e = validar(true);
      errBox.hidden = true;
      var claves = Object.keys(e);
      if (claves.length) {
        errBox.hidden = false;
        errBox.innerHTML = '<div class="notice bad">' + icon('i-alert') + '<span><b>Faltan ' + claves.length + (claves.length === 1 ? ' dato' : ' datos') + '.</b> Revisa los campos marcados en rojo.</span></div>';
        var primero = $('.is-invalid', form);
        if (primero) { var f = $('input,button,select,textarea', primero); if (f) f.focus(); }
        return;
      }
      var fc = fCar.get();
      var solId;
      try {
        solId = modo === 'nuevo' ? await obtenerSolicitanteUsuarioId() : combos.solicitante_id.get();
      } catch (errSol) {
        errBox.hidden = false;
        errBox.innerHTML = '<div class="notice bad">' + icon('i-alert') + '<span><b>No se pudo asignar el solicitante.</b> ' + esc(mensajeError(errSol)) + '</span></div>';
        return;
      }
      var datos = {
        anio_surtido: +selAnio.value,
        mes_surtido: (esTipoFarmacia(inTipo.value) && selMesForm && selMesForm.value) ? +selMesForm.value : null,
        cliente_id: combos.cliente_id.get(),
        proveedor_id: combos.proveedor_id.get(),
        solicitante_id: solId,
        tipo_servicio_id: tipoId,
        contrarrecibo: limpiar(inContra.value) || null,
        nur: limpiar(inNur.value),
        cpt: limpiar(inCpt.value).toUpperCase(),
        descripcion: limpiar(inDesc.value).toUpperCase(),
        fecha_solicitud: fSol.get(),
        fecha_carga: fc || null,
        estatus: fc ? ESTATUS.CARG : selEst.value,
        id_ticket: inTicket ? (limpiar(inTicket.value).toUpperCase() || null) : null,
        notas: limpiar(inNotas.value) || null
      };
      if (chkRev && chkRev.checked) { datos.requiere_revision = false; }

      // NUR repetido: confirmar
      var rep = await sb.from('v_agregados').select('id,cpt,descripcion,fecha_solicitud,proveedor').eq('nur', datos.nur).eq('eliminado', false).limit(5);
      var otros = (rep.data || []).filter(function (x) { return !reg || x.id !== reg.id; });
      if (otros.length && !(reg && datos.nur === reg.nur)) {
        var ok = await confirmar('Este NUR ya existe',
          '<p class="card-hint" style="margin-bottom:10px">El NUR <b>' + esc(datos.nur) + '</b> ya está registrado:</p>' +
          '<ul style="margin:0;padding-left:18px;font-size:13px">' + otros.map(function (x) { return '<li>' + esc(x.cpt + ' · ' + x.descripcion) + ' — ' + esc(x.proveedor) + ', ' + isoADMY(x.fecha_solicitud) + '</li>'; }).join('') + '</ul>' +
          '<p class="card-hint" style="margin-top:10px">¿Es otro estudio del mismo paciente? Si es así, guárdalo.</p>', 'Guardar de todas formas');
        if (!ok) { inNur.focus(); return; }
      }

      var btn = $('button[type="submit"]', form);
      cargando(btn, true);
      var r = modo === 'nuevo'
        ? await sb.from('agregados').insert(datos).select('id').single()
        : await sb.from('agregados').update(datos).eq('id', reg.id).select('id').single();
      cargando(btn, false);
      if (r.error) {
        errBox.hidden = false;
        errBox.innerHTML = '<div class="notice bad">' + icon('i-alert') + '<span><b>No se guardó.</b> ' + esc(mensajeError(r.error)) + '</span></div>';
        return;
      }
      state.consultaSucia = true;
      actualizarContadorNav();
      if (state.anios.indexOf(datos.anio_surtido) < 0) cargarCatalogos();
      if (modo === 'nuevo') {
        toast('ok', 'Agregado guardado', 'NUR ' + datos.nur + ' · ' + datos.cpt + (datos.fecha_carga ? ' · cargado' : ''));
        if (cfg.onCreado) cfg.onCreado({ id_ticket: datos.id_ticket, contrarrecibo: datos.contrarrecibo, nur: datos.nur, cpt: datos.cpt, descripcion: datos.descripcion, tipo_servicio: nombreDe('tipos_servicio', datos.tipo_servicio_id) });
        limpiarParaSiguiente();
      } else {
        toast('ok', 'Cambios guardados', 'NUR ' + datos.nur);
        if (cfg.onGuardado) cfg.onGuardado(r.data.id);
      }
    });

    // Después de guardar limpio solo lo del estudio, para capturar el siguiente rápido.
    function limpiarParaSiguiente() {
      // Se conservan cliente, proveedor, solicitante, tipo, contrarrecibo, año y fecha de solicitud
      inNur.value = ''; inCpt.value = ''; inDesc.value = ''; inNotas.value = '';
      if (modoCat) { tipoId = null; inTipo.value = ''; cpt.resuelto = ''; cpt.error = null; cpt.opciones = null; bloquearAuto(true); actualizarMesVisibilidad(); }
      fCar.set(null); sincronizarEstatus(); selEst.value = ESTATUS.PEND; estatusPrevio = ESTATUS.PEND;
      tocado = {}; intentoGuardar = false;
      ['nur', 'cpt'].forEach(quitarNota);
      validar(); actualizarVivo(); errBox.hidden = true;
      inNur.focus();
    }
    var bReset = $('[data-reset]', acciones);
    if (bReset) bReset.addEventListener('click', function () {
      Formulario(contenedor, cfg);
      $('.combo-btn', contenedor).focus();
    });
    var bCancel = $('[data-cancel]', acciones);
    if (bCancel) bCancel.addEventListener('click', function () { if (cfg.onCancelar) cfg.onCancelar(); });

    // Enter en un campo de texto pasa al siguiente (como en Excel), no envía
    form.addEventListener('keydown', function (e) {
      if (e.key !== 'Enter' || e.defaultPrevented || e.target.tagName === 'TEXTAREA' || e.target.type === 'submit' || e.target.tagName === 'BUTTON') return;
      if (e.ctrlKey || e.metaKey) { e.preventDefault(); form.requestSubmit(); return; }
      e.preventDefault();
      var focos = $$('input:not([disabled]):not([type=checkbox]), select:not([disabled]), textarea, .combo-btn', form).filter(function (x) { return x.offsetParent !== null && !x.readOnly; });
      var i = focos.indexOf(e.target);
      if (i >= 0 && focos[i + 1]) focos[i + 1].focus();
    });

    document.addEventListener('catalogos', pintarAnios);
    return { form: form, focus: function () { combos.cliente_id.focus(); } };
  }

  /* =========================================================================
     6. CONSULTA
     ========================================================================= */
  var COLS = [
    { k: 'anio_surtido', t: 'Año', cls: 'c-num' },
    { k: 'mes_surtido', t: 'Mes', cls: 'c-num' },
    { k: 'cliente', t: 'Cliente' },
    { k: 'proveedor', t: 'Proveedor', cls: 'c-prov' },
    { k: 'contrarrecibo', t: 'Contrarrecibo', cls: 'c-num' },
    { k: 'id_ticket', t: 'ID Ticket', cls: 'c-num' },
    { k: 'nur', t: 'NUR', cls: 'c-nur' },
    { k: 'cpt', t: 'CPT', cls: 'c-num' },
    { k: 'descripcion', t: 'Descripción', cls: 'c-desc' },
    { k: 'tipo_servicio', t: 'Tipo de servicio' },
    { k: 'solicitante', t: 'Solicitante' },
    { k: 'fecha_solicitud', t: 'Fecha solicitud', cls: 'c-date' },
    { k: 'fecha_carga', t: 'Fecha de carga', cls: 'c-date' },
    { k: 'estatus', t: 'Estatus' },
    { k: 'estatus_operaciones', t: 'Estatus operaciones' },
    { k: 'notas', t: 'Notas', cls: 'c-notes' }
  ];
  var Q = {
    anio: null, mes: null, q: '', ticket: '', cliente_id: null, proveedor_id: null, tipo_servicio_id: [], solicitante_id: null,
    estatus: '', ops: '', desde: null, hasta: null, revision: false, bajas: false,
    orden: 'fecha_solicitud', asc: false, pagina: 0, tam: 50
  };
  var filas = [];
  var filtros = {};
  var pedido = 0;

  // Armo la pantalla de Consulta: encabezados ordenables, filtros, paginación, exportar y acciones por renglón.
  function iniciarConsulta() {
    Q.anio = null;
    // Encabezados ordenables
    $('#grid-head').innerHTML = '<th class="c-sel"><input type="checkbox" id="sel-all" title="Seleccionar los de esta página" aria-label="Seleccionar todos los de esta página"></th>' + COLS.map(function (c) {
      return '<th class="' + (c.cls || '') + '" data-k="' + c.k + '"><button type="button">' + c.t + ' <span class="sort">↕</span></button></th>';
    }).join('') + '<th class="c-actions"><span class="sr-only">Acciones</span></th>';
    $('#grid-head').addEventListener('click', function (e) {
      var th = e.target.closest('th[data-k]'); if (!th) return;
      if (Q.orden === th.dataset.k) Q.asc = !Q.asc; else { Q.orden = th.dataset.k; Q.asc = true; }
      Q.pagina = 0; cargarTabla();
    });

    pintarFiltroAnios();
    document.addEventListener('catalogos', pintarFiltroAnios);
    $('#f-anio').addEventListener('change', function () { Q.anio = this.value ? +this.value : null; Q.pagina = 0; recargar(); });
    var selMes = $('#f-mes');
    if (selMes) {
      selMes.innerHTML = '<option value="">Todos los meses</option>' + MESES.map(function (m, i) {
        return '<option value="' + (i + 1) + '">' + m.charAt(0).toUpperCase() + m.slice(1) + '</option>';
      }).join('');
      selMes.addEventListener('change', function () { Q.mes = this.value ? +this.value : null; Q.pagina = 0; recargar(); });
    }
    $('#f-q').addEventListener('input', debounce(function () { Q.q = this.value; Q.pagina = 0; cargarTabla(); }, 300));
    if ($('#f-ticket')) $('#f-ticket').addEventListener('input', debounce(function () { Q.ticket = this.value; Q.pagina = 0; cargarTabla(); }, 300));
    $('#f-estatus').addEventListener('change', function () { Q.estatus = this.value; Q.pagina = 0; cargarTabla(); });
    $('#f-ops').addEventListener('change', function () { Q.ops = this.value; Q.pagina = 0; pintarKpiActivo(); cargarTabla(); });
    $('#f-revision').addEventListener('change', function () { Q.revision = this.checked; Q.pagina = 0; cargarTabla(); });
    $('#f-bajas').addEventListener('change', function () { Q.bajas = this.checked; Q.pagina = 0; cargarTabla(); });
    $$('.combo[data-filter]').forEach(function (host) {
      var k = host.dataset.filter;
      if (k === 'tipo_servicio_id') {
        filtros[k] = ComboMulti(host, { catalog: host.dataset.catalog, emptyLabel: 'Todos', includeInactive: true, onChange: function (v) { Q[k] = v; Q.pagina = 0; cargarTabla(); } });
      } else {
        filtros[k] = Combo(host, { catalog: host.dataset.catalog, emptyLabel: 'Todos', includeInactive: true, onChange: function (v) { Q[k] = v; Q.pagina = 0; cargarTabla(); } });
      }
    });
    filtros.desde = DateInput($('[data-date="f-desde"]'), { onChange: function (v) { Q.desde = v && v !== 'invalid' ? v : null; Q.pagina = 0; cargarTabla(); } });
    filtros.hasta = DateInput($('[data-date="f-hasta"]'), { onChange: function (v) { Q.hasta = v && v !== 'invalid' ? v : null; Q.pagina = 0; cargarTabla(); } });
    $('#btn-more').addEventListener('click', function () {
      var fm = $('#filters-more'); fm.hidden = !fm.hidden;
      $('span', this).textContent = fm.hidden ? 'Más filtros' : 'Menos filtros';
    });
    $('#btn-clear').addEventListener('click', limpiarFiltros);
    $('#btn-refresh').addEventListener('click', recargar);
    $('#btn-export').addEventListener('click', exportarConsulta);
    $('#page-size').addEventListener('change', function () { Q.tam = +this.value; Q.pagina = 0; cargarTabla(); });
    $('#pg-prev').addEventListener('click', function () { if (Q.pagina > 0) { Q.pagina--; cargarTabla(); } });
    $('#pg-next').addEventListener('click', function () { Q.pagina++; cargarTabla(); });
    $$('.kpi').forEach(function (b) {
      b.addEventListener('click', function () {
        var v = b.dataset.kpi === 'todos' ? '' : b.dataset.kpi;
        Q.ops = Q.ops === v ? '' : v;
        $('#f-ops').value = Q.ops;
        if (Q.ops) $('#filters-more').hidden = false, $('#btn-more span').textContent = 'Menos filtros';
        Q.pagina = 0; pintarKpiActivo(); cargarTabla();
      });
    });
    $('#grid-body').addEventListener('click', accionFila);
  }

  // Lleno el filtro de año surtido con los años que existen en la base.
  function pintarFiltroAnios() {
    var sel = $('#f-anio'); if (!sel) return;
    sel.innerHTML = '<option value="">Todos los años</option>' + state.anios.map(function (a) { return '<option value="' + a + '">' + a + '</option>'; }).join('');
    sel.value = Q.anio == null ? '' : String(Q.anio);
  }
  // Marco el indicador (semáforo) que está filtrando la tabla.
  function pintarKpiActivo() {
    $$('.kpi').forEach(function (b) { b.setAttribute('aria-pressed', String((b.dataset.kpi === 'todos' ? '' : b.dataset.kpi) === Q.ops && !!Q.ops)); });
  }
  // ¿Hay algún filtro activo? Sirve para mostrar el botón "Limpiar filtros".
  function hayFiltros() {
    return !!(Q.mes || Q.q || Q.ticket || Q.cliente_id || Q.proveedor_id || Q.tipo_servicio_id.length || Q.solicitante_id || Q.estatus || Q.ops || Q.desde || Q.hasta || Q.revision || Q.bajas);
  }
  // Quito todos los filtros de la Consulta.
  function limpiarFiltros() {
    Q.mes = null; Q.q = ''; Q.ticket = ''; Q.cliente_id = Q.proveedor_id = Q.solicitante_id = null; Q.tipo_servicio_id = [];
    Q.estatus = Q.ops = ''; Q.desde = Q.hasta = null; Q.revision = Q.bajas = false; Q.pagina = 0;
    if ($('#f-mes')) $('#f-mes').value = '';
    if ($('#f-ticket')) $('#f-ticket').value = '';
    $('#f-q').value = ''; $('#f-estatus').value = ''; $('#f-ops').value = '';
    $('#f-revision').checked = false; $('#f-bajas').checked = false;
    ['cliente_id', 'proveedor_id', 'solicitante_id'].forEach(function (k) { filtros[k].set(null); });
    filtros.tipo_servicio_id.set([]);
    filtros.desde.set(null); filtros.hasta.set(null);
    pintarKpiActivo(); recargar();
  }

  function aplicarFiltroMes(q) {
    if (!Q.mes) return q;
    var rango = function (a, m) {
      var ult = new Date(Date.UTC(a, m, 0)).getUTCDate();
      return { d: a + '-' + pad2(m) + '-01', h: a + '-' + pad2(m) + '-' + pad2(ult) };
    };
    if (Q.anio) {
      var r = rango(Q.anio, Q.mes);
      return q.or('mes_surtido.eq.' + Q.mes + ',and(mes_surtido.is.null,fecha_solicitud.gte.' + r.d + ',fecha_solicitud.lte.' + r.h + ')');
    }
    var anios = state.anios.length ? state.anios : [anioActual()];
    var porFecha = anios.map(function (a) {
      var r = rango(a, Q.mes);
      return 'and(mes_surtido.is.null,fecha_solicitud.gte.' + r.d + ',fecha_solicitud.lte.' + r.h + ')';
    });
    return q.or(['mes_surtido.eq.' + Q.mes].concat(porFecha).join(','));
  }

  // Traduzco los filtros de pantalla a la consulta de Supabase (año, mes, cliente, fechas, búsqueda libre, etc.).
  function aplicarFiltros(q, opts) {
    opts = opts || {};
    if (!Q.bajas) q = q.eq('eliminado', false);
    if (Q.anio) q = q.eq('anio_surtido', Q.anio);
    q = aplicarFiltroMes(q);
    ['cliente_id', 'proveedor_id', 'solicitante_id'].forEach(function (k) { if (Q[k]) q = q.eq(k, Q[k]); });
    if (Q.tipo_servicio_id && Q.tipo_servicio_id.length) q = q.in('tipo_servicio_id', Q.tipo_servicio_id);
    if (Q.estatus) q = q.eq('estatus', Q.estatus);
    if (Q.ops && !opts.sinOps) q = q.eq('estatus_operaciones', Q.ops);
    if (Q.desde) q = q.gte('fecha_solicitud', Q.desde);
    if (Q.hasta) q = q.lte('fecha_solicitud', Q.hasta);
    if (Q.revision) q = q.eq('requiere_revision', true);
    var tk = limpiar(Q.ticket).replace(/[,()*%:"\\]/g, ' ').trim();
    if (tk) q = q.ilike('id_ticket', '%' + tk + '%');
    var s = limpiar(Q.q).replace(/[,()*%:"\\]/g, ' ').trim();
    if (s) {
      var pat = '%' + s.replace(/\s+/g, '%') + '%';
      q = q.or(['nur', 'cpt', 'descripcion', 'contrarrecibo', 'id_ticket', 'proveedor', 'notas'].map(function (c) { return c + '.ilike.' + pat; }).join(','));
    }
    return q;
  }

  // Traigo una página de registros de la vista v_agregados con los filtros y el orden elegidos.
  async function cargarTabla() {
    var mio = ++pedido;
    var body = $('#grid-body');
    $('#btn-clear').hidden = !hayFiltros();
    $$('#grid-head th[data-k]').forEach(function (th) {
      var on = th.dataset.k === Q.orden;
      if (on) th.setAttribute('aria-sort', Q.asc ? 'ascending' : 'descending'); else th.removeAttribute('aria-sort');
      $('.sort', th).textContent = on ? (Q.asc ? '↑' : '↓') : '↕';
    });
    if (!filas.length) body.innerHTML = Array(8).join('<tr class="skeleton">' + Array(COLS.length + 3).join('<td><div></div></td>') + '</tr>');
    var desde = Q.pagina * Q.tam;
    var q = aplicarFiltros(sb.from('v_agregados').select('*', { count: 'exact' }))
      .order(Q.orden, { ascending: Q.asc, nullsFirst: false })
      .order('id', { ascending: false })
      .range(desde, desde + Q.tam - 1);
    var r = await q;
    if (mio !== pedido) return;
    if (r.error) {
      body.innerHTML = '<tr><td colspan="' + (COLS.length + 2) + '"><div class="empty"><strong>No se pudo consultar</strong>' + esc(mensajeError(r.error)) + '</div></td></tr>';
      return;
    }
    filas = r.data;
    var total = r.count || 0;
    if (!filas.length && Q.pagina > 0 && total > 0) { Q.pagina = Math.max(0, Math.ceil(total / Q.tam) - 1); return cargarTabla(); }
    pintarFilas();
    pintarSeleccion();
    var paginas = Math.max(1, Math.ceil(total / Q.tam));
    $('#pager-info').textContent = total ? ('Mostrando ' + (desde + 1).toLocaleString('es-MX') + '–' + (desde + filas.length).toLocaleString('es-MX') + ' de ' + total.toLocaleString('es-MX')) : 'Sin registros';
    $('#pg-label').textContent = (Q.pagina + 1) + ' / ' + paginas;
    $('#pg-prev').disabled = Q.pagina === 0;
    $('#pg-next').disabled = Q.pagina >= paginas - 1;
    state.consultaSucia = false;
  }

  // Selección para copiar varios a la vez (se conserva al cambiar de página o de búsqueda)
  var seleccion = new Map();
  // Barra "N seleccionados · Copiar para correo" cuando hay casillas marcadas.
  function pintarSeleccion() {
    var bar = $('#sel-bar');
    if (!bar) {
      bar = document.createElement('span');
      bar.id = 'sel-bar'; bar.className = 'sel-bar'; bar.hidden = true;
      bar.innerHTML = '<span data-n></span><button type="button" class="btn-primary" data-copiar>' + icon('i-copy') + 'Copiar para correo</button>' +
        '<button type="button" class="icon-btn sm plain" data-limpiar-sel title="Quitar selección" aria-label="Quitar selección">' + icon('i-x') + '</button>';
      $('#btn-refresh').parentNode.insertBefore(bar, $('#btn-refresh'));
      $('[data-copiar]', bar).addEventListener('click', function () { copiarParaCorreo(Array.from(seleccion.values())); });
      $('[data-limpiar-sel]', bar).addEventListener('click', function () { seleccion.clear(); pintarFilas(); pintarSeleccion(); });
    }
    var n = seleccion.size;
    bar.hidden = !n;
    $('[data-n]', bar).textContent = n + (n === 1 ? ' seleccionado' : ' seleccionados');
    var todos = $('#sel-all');
    if (todos) {
      var enPagina = filas.filter(function (r) { return seleccion.has(r.id); }).length;
      todos.checked = filas.length > 0 && enPagina === filas.length;
      todos.indeterminate = enPagina > 0 && enPagina < filas.length;
    }
  }
  document.addEventListener('change', function (e) {
    var t = e.target;
    if (t.id === 'sel-all') {
      filas.forEach(function (r) { if (t.checked) seleccion.set(r.id, r); else seleccion.delete(r.id); });
      pintarFilas(); pintarSeleccion();
    } else if (t.dataset && t.dataset.sel != null && t.closest('#grid-body')) {
      var r = filas[+t.dataset.sel]; if (!r) return;
      if (t.checked) seleccion.set(r.id, r); else seleccion.delete(r.id);
      t.closest('tr').classList.toggle('is-selected', t.checked);
      pintarSeleccion();
    }
  });

  // Dibujo los renglones de la tabla de Consulta con sus botones de acción.
  function pintarFilas() {
    var body = $('#grid-body');
    if (!filas.length) {
      body.innerHTML = '<tr><td colspan="' + (COLS.length + 2) + '"><div class="empty"><strong>No hay registros con estos filtros</strong>' +
        (hayFiltros() ? '<button type="button" class="linkish" data-limpiar>Limpiar filtros</button>' : '<a class="linkish" href="#nuevo">Capturar un agregado</a>') + '</div></td></tr>';
      var bl = $('[data-limpiar]', body); if (bl) bl.onclick = limpiarFiltros;
      return;
    }
    body.innerHTML = filas.map(function (r, i) {
      var flag = r.requiere_revision ? '<span class="flag" title="' + esc('Requiere revisión: ' + (r.motivo_revision || '')) + '">' + icon('i-flag') + '</span>' : '';
      var acc = r.eliminado
        ? '<button class="icon-btn sm plain" data-a="hist" title="Historial" aria-label="Historial">' + icon('i-history') + '</button>' +
          '<button class="icon-btn sm plain ok" data-a="reactivar" title="Reactivar" aria-label="Reactivar">' + icon('i-undo') + '</button>'
        : (r.estatus !== ESTATUS.CARG ? '<button class="icon-btn sm plain ok" data-a="carga" title="Capturar fecha de carga" aria-label="Capturar fecha de carga">' + icon('i-truck') + '</button>' : '') +
          '<button class="icon-btn sm plain" data-a="copiar" title="Copiar para correo" aria-label="Copiar para correo">' + icon('i-copy') + '</button>' +
          '<button class="icon-btn sm plain" data-a="editar" title="Editar" aria-label="Editar">' + icon('i-edit') + '</button>' +
          '<button class="icon-btn sm plain" data-a="hist" title="Historial" aria-label="Historial">' + icon('i-history') + '</button>' +
          '<button class="icon-btn sm plain bad" data-a="baja" title="Dar de baja" aria-label="Dar de baja">' + icon('i-trash') + '</button>';
      var marcado = seleccion.has(r.id);
      var clases = (r.eliminado ? 'is-deleted' : '') + (marcado ? ' is-selected' : '');
      return '<tr data-i="' + i + '" class="' + clases.trim() + '"' + (r.eliminado ? ' title="' + esc('Baja: ' + (r.motivo_baja || '')) + '"' : '') + '>' +
        '<td class="c-sel"><input type="checkbox" data-sel="' + i + '"' + (marcado ? ' checked' : '') + ' aria-label="Seleccionar NUR ' + esc(r.nur) + '"></td>' +
        '<td class="c-num">' + r.anio_surtido + '</td>' +
        '<td class="c-num">' + (r.mes_surtido ? esc(nombreMes(r.mes_surtido)) : '—') + '</td>' +
        '<td>' + esc(r.cliente) + '</td>' +
        '<td class="c-prov">' + esc(r.proveedor) + '</td>' +
        '<td class="c-num">' + esc(r.contrarrecibo || '') + '</td>' +
        '<td class="c-num">' + esc(r.id_ticket || '') + '</td>' +
        '<td class="c-nur">' + esc(r.nur) + flag + '</td>' +
        '<td class="c-num">' + esc(r.cpt) + '</td>' +
        '<td class="c-desc">' + esc(r.descripcion) + '</td>' +
        '<td>' + esc(r.tipo_servicio) + '</td>' +
        '<td>' + esc(r.solicitante) + '</td>' +
        '<td class="c-date">' + isoADMY(r.fecha_solicitud) + '</td>' +
        '<td class="c-date">' + (r.fecha_carga ? isoADMY(r.fecha_carga) : '<span class="muted">—</span>') + '</td>' +
        '<td>' + badgeEstatus(r.estatus) + '</td>' +
        '<td>' + badgeOps(r.estatus_operaciones, r.dias_transcurridos) + marcaSolicitado(r) + '</td>' +
        '<td class="c-notes">' + esc(r.notas || '') + '</td>' +
        '<td class="c-actions"><div class="row-actions">' + acc + '</div></td></tr>';
    }).join('');
  }

  // Cuento registros del año/mes: total, completados, en tiempo y que requieren actualización (semáforo de arriba).
  async function cargarKpis() {
    function cuenta(ops) {
      var q = sb.from('v_agregados').select('id', { count: 'exact', head: true }).eq('eliminado', false);
      if (Q.anio) q = q.eq('anio_surtido', Q.anio);
      q = aplicarFiltroMes(q);
      if (ops) q = q.eq('estatus_operaciones', ops);
      return q;
    }
    var r = await Promise.all([cuenta(null), cuenta(OPS.OK), cuenta(OPS.TIEMPO), cuenta(OPS.CAMBIO)]);
    if (r.some(function (x) { return x.error; })) return;
    var n = r.map(function (x) { return x.count || 0; });
    $('#k-total').textContent = n[0].toLocaleString('es-MX');
    $('#k-ok').textContent = n[1].toLocaleString('es-MX');
    $('#k-warn').textContent = n[2].toLocaleString('es-MX');
    $('#k-bad').textContent = n[3].toLocaleString('es-MX');
    var t = n[0] || 1;
    $('#m-ok').style.width = (n[1] / t * 100) + '%';
    $('#m-warn').style.width = (n[2] / t * 100) + '%';
    $('#m-bad').style.width = (n[3] / t * 100) + '%';
    var mesNom = Q.mes ? MESES[Q.mes - 1].charAt(0).toUpperCase() + MESES[Q.mes - 1].slice(1) + ' ' : '';
    $$('.kpi-label', $('.kpis'))[0].textContent = 'Registros ' + mesNom + (Q.anio || '(todos los años)');
  }

  // Número rojo junto a "Consulta": solicitudes con más de 4 días sin cargar.
  async function actualizarContadorNav() {
    var r = await sb.from('v_pendientes_vencidos').select('id', { count: 'exact', head: true });
    if (r.error) return;
    var n = r.count || 0;
    var el = $('#nav-vencidos');
    el.hidden = !n; el.textContent = n; el.title = n + ' solicitudes con más de ' + DIAS_LIMITE + ' días sin cargar';
    var ac = $('#alert-count'); if (ac) ac.textContent = n.toLocaleString('es-MX');
  }

  // Vuelvo a cargar indicadores, tabla y contador.
  function recargar() { cargarKpis(); cargarTabla(); actualizarContadorNav(); }

  // Trae todos los registros que cumplen los filtros, de 1000 en 1000
  // Supabase entrega máximo 1000 registros por consulta; aquí los traigo todos de 1000 en 1000.
  async function traerTodo(construir) {
    var todo = [], desde = 0, lote = 1000;
    for (;;) {
      var r = await construir().range(desde, desde + lote - 1);
      if (r.error) throw r.error;
      todo = todo.concat(r.data);
      if (r.data.length < lote) break;
      desde += lote;
    }
    return todo;
  }

  // Exporto a Excel exactamente lo que está filtrado en Consulta.
  async function exportarConsulta() {
    var btn = $('#btn-export');
    cargando(btn, true, 'Exportando…');
    try {
      var datos = await traerTodo(function () {
        return aplicarFiltros(sb.from('v_agregados').select('*')).order(Q.orden, { ascending: Q.asc, nullsFirst: false }).order('id', { ascending: false });
      });
      var wb = window.ExcelRespaldo.consulta(window.XLSX, datos);
      var nombre = 'CONSULTA_AGREGADOS_' + hoyISO() + '.xlsx';
      window.XLSX.writeFile(wb, nombre);
      toast('ok', 'Excel descargado', datos.length.toLocaleString('es-MX') + ' registros · ' + nombre);
    } catch (e) {
      toast('bad', 'No se pudo exportar', mensajeError(e));
    }
    cargando(btn, false);
  }

  /* =========================================================================
     7. ACCIONES POR REGISTRO
     ========================================================================= */
  var actual = null; // fila sobre la que se actúa
  var fCarga = null;

  // Cierro cualquier ventana abierta (por ejemplo al cerrar sesión).
  function cerrarDialogos() { $$('dialog[open]').forEach(function (d) { d.close(); }); }
  $$('dialog').forEach(function (d) {
    d.addEventListener('click', function (e) { if (e.target.closest('[data-close]')) d.close(); });
    d.addEventListener('cancel', function (e) { if (popAbierto) { e.preventDefault(); cerrarPop(); } });
    d.addEventListener('close', cerrarPop);
  });

  // Texto corto de un registro (NUR · CPT · proveedor) para títulos de ventanas.
  function resumenFila(r) { return 'NUR ' + r.nur + ' · ' + r.cpt + ' · ' + r.proveedor; }

  // Qué hacer al dar clic en los íconos de cada renglón: cargar, copiar, editar, historial, baja o reactivar.
  async function accionFila(e) {
    var b = e.target.closest('button[data-a]'); if (!b) return;
    var r = filas[+b.closest('tr').dataset.i]; if (!r) return;
    actual = r;
    var a = b.dataset.a;
    if (a === 'editar') abrirEdicion(r);
    else if (a === 'carga') abrirCarga(r);
    else if (a === 'baja') abrirBaja(r);
    else if (a === 'hist') abrirHistorial(r);
    else if (a === 'reactivar') reactivar(r);
    else if (a === 'copiar') copiarParaCorreo([r]);
  }

  // Abro la ventana de edición con la versión más reciente del registro.
  async function abrirEdicion(r) {
    // Se lee de nuevo para editar la versión más reciente
    var f = await sb.from('v_agregados').select('*').eq('id', r.id).single();
    if (f.error) { toast('bad', 'No se pudo abrir', mensajeError(f.error)); return; }
    var dlg = $('#dlg-edit');
    $('#dlg-edit-sub').textContent = resumenFila(f.data);
    dlg.showModal();
    Formulario($('#form-edit'), {
      modo: 'editar', registro: f.data,
      onGuardado: function () { dlg.close(); cargarTabla(); cargarKpis(); },
      onCancelar: function () { dlg.close(); }
    });
    var primero = $('#form-edit .combo-btn'); if (primero) primero.focus();
  }

  // Ventana rápida para capturar la fecha de carga (pasa a CARGADO / COMPLETADO).
  function abrirCarga(r) {
    var dlg = $('#dlg-carga');
    $('#dlg-carga-sub').textContent = resumenFila(r) + ' · solicitado el ' + isoADMY(r.fecha_solicitud);
    $('#carga-error').hidden = true;
    fCarga = DateInput($('[data-date="carga-fecha"]'), { value: hoyISO(), min: function () { return r.fecha_solicitud; }, max: hoyISO, clearable: false, id: 'carga-input' });
    $('[data-date="carga-fecha"]').previousElementSibling.setAttribute('for', 'carga-input');
    dlg.showModal();
    fCarga.focus(); fCarga.input.select();
  }
  $('#carga-save').addEventListener('click', async function () {
    var v = fCarga.get(), err = $('#carga-error'), hoy = hoyISO();
    var msg = !v ? 'Escribe o elige la fecha.' : v === 'invalid' ? 'Fecha no válida. Usa dd/mm/aaaa.' : v > hoy ? 'No puede ser una fecha futura.' : v < actual.fecha_solicitud ? 'No puede ser anterior a la fecha de solicitud (' + isoADMY(actual.fecha_solicitud) + ').' : '';
    if (msg) { err.textContent = msg; err.hidden = false; return; }
    cargando(this, true);
    var r = await sb.from('agregados').update({ fecha_carga: v }).eq('id', actual.id).select('id').single();
    cargando(this, false);
    if (r.error) { err.textContent = mensajeError(r.error); err.hidden = false; return; }
    $('#dlg-carga').close();
    toast('ok', 'Marcado como cargado', 'NUR ' + actual.nur + ' · ' + isoADMY(v));
    cargarTabla(); cargarKpis(); actualizarContadorNav();
  });
  $('#dlg-carga').addEventListener('keydown', function (e) { if (e.key === 'Enter' && !popAbierto) { e.preventDefault(); $('#carga-save').click(); } });

  // Ventana para dar de baja: pide motivo obligatorio. Nunca se borra el registro.
  function abrirBaja(r) {
    $('#dlg-baja-sub').textContent = resumenFila(r);
    $('#baja-motivo').value = '';
    $('#baja-error').hidden = true;
    $('#dlg-baja').showModal();
    $('#baja-motivo').focus();
  }
  $('#baja-save').addEventListener('click', async function () {
    var motivo = limpiar($('#baja-motivo').value);
    if (!motivo) { $('#baja-error').hidden = false; $('#baja-motivo').focus(); return; }
    cargando(this, true, 'Dando de baja…');
    var r = await sb.from('agregados').update({ eliminado: true, motivo_baja: motivo, eliminado_en: new Date().toISOString(), eliminado_por: state.user.email }).eq('id', actual.id).select('id').single();
    cargando(this, false);
    if (r.error) { $('#baja-error').textContent = mensajeError(r.error); $('#baja-error').hidden = false; return; }
    $('#dlg-baja').close();
    toast('ok', 'Registro dado de baja', 'Puedes verlo con “Mostrar bajas” y reactivarlo.');
    cargarTabla(); cargarKpis(); actualizarContadorNav();
  });

  // Regreso un registro dado de baja a activo.
  async function reactivar(r) {
    var ok = await confirmar('¿Reactivar este registro?', '<p class="card-hint">' + esc(resumenFila(r)) + '</p><p class="card-hint mt-8">Motivo de la baja: ' + esc(r.motivo_baja || '—') + '</p>', 'Reactivar');
    if (!ok) return;
    var u = await sb.from('agregados').update({ eliminado: false, eliminado_en: null, eliminado_por: null, motivo_baja: null }).eq('id', r.id).select('id').single();
    if (u.error) { toast('bad', 'No se pudo reactivar', mensajeError(u.error)); return; }
    toast('ok', 'Registro reactivado', 'NUR ' + r.nur);
    cargarTabla(); cargarKpis(); actualizarContadorNav();
  }

  var CAMPOS_HIST = {
    anio_surtido: 'Año surtido', mes_surtido: 'Mes surtido', id_ticket: 'ID Ticket', cliente_id: 'Cliente', proveedor_id: 'Proveedor', contrarrecibo: 'Contrarrecibo', nur: 'NUR', cpt: 'CPT',
    descripcion: 'Descripción', tipo_servicio_id: 'Tipo de servicio', solicitante_id: 'Solicitante', fecha_solicitud: 'Fecha solicitud',
    fecha_carga: 'Fecha de carga', estatus: 'Estatus', notas: 'Notas', requiere_revision: 'Requiere revisión', eliminado: 'Dado de baja', motivo_baja: 'Motivo de baja', solicitado_proveedor: 'Solicitado al proveedor'
  };
  var CAT_DE = { cliente_id: 'clientes', proveedor_id: 'proveedores', tipo_servicio_id: 'tipos_servicio', solicitante_id: 'solicitantes' };
  // Muestro un valor del historial de forma legible (nombres en lugar de ids, fechas en dd/mm/aaaa).
  function valorHist(k, v) {
    if (v == null || v === '') return '—';
    if (CAT_DE[k]) return nombreDe(CAT_DE[k], v) || ('#' + v);
    if (k === 'fecha_solicitud' || k === 'fecha_carga') return isoADMY(v);
    if (typeof v === 'boolean') return v ? 'Sí' : 'No';
    return String(v);
  }
  // Muestro quién cambió qué y cuándo (tabla agregados_historial, la llena un trigger en la base).
  async function abrirHistorial(r) {
    var dlg = $('#dlg-hist'), ul = $('#hist-list');
    $('#dlg-hist-sub').textContent = resumenFila(r);
    ul.innerHTML = '<li class="muted">Cargando…</li>';
    dlg.showModal();
    var h = await sb.from('agregados_historial').select('*').eq('agregado_id', r.id).order('fecha', { ascending: false });
    if (h.error) { ul.innerHTML = '<li>' + esc(mensajeError(h.error)) + '</li>'; return; }
    var items = h.data.map(function (x) {
      var op = { INSERT: 'Alta', UPDATE: 'Cambio', BAJA: 'Baja', DELETE: 'Borrado' }[x.operacion] || x.operacion;
      var filasDiff = '';
      if (x.operacion !== 'INSERT' && x.datos_antes && x.datos_despues) {
        Object.keys(CAMPOS_HIST).forEach(function (k) {
          var a = x.datos_antes[k], d = x.datos_despues[k];
          if (JSON.stringify(a) !== JSON.stringify(d)) filasDiff += '<tr><td>' + CAMPOS_HIST[k] + '</td><td><span class="old">' + esc(valorHist(k, a)) + '</span> → <span class="new">' + esc(valorHist(k, d)) + '</span></td></tr>';
        });
      }
      if (x.operacion === 'INSERT') filasDiff = '<tr><td>Capturado</td><td>' + esc(valorHist('cpt', x.datos_despues && x.datos_despues.cpt)) + ' · ' + esc(valorHist('descripcion', x.datos_despues && x.datos_despues.descripcion)) + '</td></tr>';
      return '<li><div class="h-top"><span class="h-op">' + op + '</span><span>' + esc(fechaHora(x.fecha)) + ' · ' + esc(x.usuario || 'sistema') + '</span></div>' +
        (filasDiff ? '<table>' + filasDiff + '</table>' : '<p class="muted mt-8" style="font-size:12.5px">Sin cambios en los datos visibles.</p>') + '</li>';
    });
    if (r.origen === 'EXCEL_2026') {
      items.push('<li><div class="h-top"><span class="h-op">Migrado del Excel</span><span>Fila ' + r.fila_excel + ' de AGREGADOS 2026</span></div>' +
        '<p class="muted mt-8" style="font-size:12.5px">La copia exacta de la fila original se conserva en la base (tabla agregados_excel_original).</p></li>');
    }
    ul.innerHTML = items.join('') || '<li class="muted">Sin movimientos registrados.</li>';
  }

  /* =========================================================================
     8. CATÁLOGOS (pantalla)
     ========================================================================= */
  var catSel = 'clientes';
  // Pantalla de Catálogos: alta, cambio de nombre y activar/desactivar (no se borra nada).
  function iniciarCatalogos() {
    pintarLadoCat();
    document.addEventListener('catalogos', function () { pintarLadoCat(); pintarCat(); });
    $('#cat-side').addEventListener('click', function (e) {
      var b = e.target.closest('button[data-cat]'); if (!b) return;
      catSel = b.dataset.cat; $('#cat-q').value = ''; $('#cat-dup').hidden = true; pintarLadoCat(); pintarCat();
      if (!$('#cat-masivo').hidden) evaluarCatMasivo();
    });
    $('#cat-q').addEventListener('input', pintarCat);
    $('#cat-new').addEventListener('input', function () {
      var v = limpiar(this.value), box = $('#cat-dup');
      var par = v ? similaresCatalogo(catSel, v) : [];
      box.hidden = !par.length;
      if (par.length) box.innerHTML = icon('i-alert') + '<span>Similares ya registrados: <b>' + par.slice(0, 6).map(function (x) { return esc(x.nombre) + (x.activo ? '' : ' (inactivo)'); }).join('</b>, <b>') + '</b></span>';
    });
    $('#cat-add').addEventListener('submit', async function (e) {
      e.preventDefault();
      var inp = $('#cat-new'), v = limpiar(inp.value).toUpperCase();
      if (!v) { inp.focus(); return; }
      var igual = state.cat[catSel].filter(function (x) { return norm(x.nombre) === norm(v); })[0];
      if (igual && igual.activo) { toast('info', 'Ya existe', igual.nombre); return; }
      var par = similaresCatalogo(catSel, v).filter(function (x) { return norm(x.nombre) !== norm(v); });
      var msg = par.length
        ? '<div class="notice warn">' + icon('i-alert') + '<span>Ya existen nombres similares: <b>' + par.slice(0, 5).map(function (x) { return esc(x.nombre); }).join('</b>, <b>') + '</b>. Si es el mismo, no lo dupliques.</span></div>'
        : '<p class="card-hint">Se dará de alta como nuevo en el catálogo.</p>';
      var ok = await confirmar('¿Autorizar alta de “' + v + '”?', msg, 'Autorizar y dar de alta');
      if (!ok) return;
      try { await altaCatalogo(catSel, v); inp.value = ''; $('#cat-dup').hidden = true; inp.focus(); }
      catch (err) { toast('bad', 'No se pudo dar de alta', mensajeError(err)); }
    });
    $('#cat-rows').addEventListener('change', async function (e) {
      var sw = e.target.closest('input[data-activo]'); if (!sw) return;
      var id = +sw.dataset.activo;
      var r = await sb.from(catSel).update({ activo: sw.checked }).eq('id', id);
      if (r.error) { sw.checked = !sw.checked; toast('bad', 'No se pudo cambiar', mensajeError(r.error)); return; }
      toast('ok', sw.checked ? 'Activado' : 'Desactivado', nombreDe(catSel, id) + (sw.checked ? '' : ' ya no aparecerá en las listas'));
      await cargarCatalogos();
    });
    $('#cat-rows').addEventListener('click', function (e) {
      var b = e.target.closest('button[data-renombrar]'); if (!b) return;
      var li = b.closest('li'), id = +b.dataset.renombrar, item = state.byId[catSel][id];
      var nameBox = $('.name', li);
      nameBox.innerHTML = '<input class="field" value="' + esc(item.nombre) + '" aria-label="Nuevo nombre" />';
      var inp = $('input', nameBox); inp.focus(); inp.select();
      var hecho = false;
      async function guardar() {
        if (hecho) return; hecho = true;
        var v = limpiar(inp.value).toUpperCase();
        if (!v || v === item.nombre) { pintarCat(); return; }
        var ok = await confirmar('¿Cambiar el nombre?', '<p class="card-hint">“' + esc(item.nombre) + '” → “<b>' + esc(v) + '</b>”</p><p class="card-hint mt-8">El cambio se verá en todos los registros que lo usan.</p>', 'Cambiar nombre');
        if (!ok) { pintarCat(); return; }
        var r = await sb.from(catSel).update({ nombre: v }).eq('id', id);
        if (r.error) toast('bad', 'No se pudo renombrar', mensajeError(r.error));
        else { toast('ok', 'Nombre actualizado', v); state.consultaSucia = true; }
        await cargarCatalogos();
      }
      inp.addEventListener('keydown', function (ev) { if (ev.key === 'Enter') { ev.preventDefault(); guardar(); } if (ev.key === 'Escape') { hecho = true; pintarCat(); } });
      inp.addEventListener('blur', guardar);
    });

    // --- Carga masiva de catálogos (pegar lista o subir Excel/CSV)
    var catMasivo = $('#cat-masivo');
    catMasivo.innerHTML =
      '<div class="toolbar" style="margin-bottom:10px">' +
        '<button type="button" class="btn-ghost btn-sm" id="cat-m-tpl">' + icon('i-download') + 'Descargar plantilla Excel</button>' +
        '<button type="button" class="btn-ghost btn-sm" id="cat-m-excel">' + icon('i-upload') + 'Subir Excel / CSV</button>' +
        '<input type="file" id="cat-m-file" accept=".xlsx,.xls,.csv" hidden />' +
        '<span class="card-hint">O pega los nombres directo abajo (uno por línea, desde Excel).</span>' +
      '</div>' +
      '<textarea id="cat-m-txt" class="field" rows="4" placeholder="Pega aquí los nombres, uno por línea…"></textarea>' +
      '<div id="cat-m-prev" class="mt-12" hidden></div>';

    var cmSt = { items: [], checks: {}, guardando: false };
    var cmTxt = $('#cat-m-txt', catMasivo), cmPrev = $('#cat-m-prev', catMasivo), cmFile = $('#cat-m-file', catMasivo);

    $$('[data-cat-modo]', $('#view-catalogos')).forEach(function (btn) {
      btn.addEventListener('click', function () {
        var mas = btn.dataset.catModo === 'masivo';
        $$('[data-cat-modo]', $('#view-catalogos')).forEach(function (b) { b.setAttribute('aria-selected', b === btn ? 'true' : 'false'); });
        $('#cat-add').hidden = mas;
        if (mas) $('#cat-dup').hidden = true;
        catMasivo.hidden = !mas;
        if (mas) evaluarCatMasivo();
      });
    });

    $('#cat-m-tpl', catMasivo).addEventListener('click', function () {
      if (!window.XLSX) return;
      var wb = XLSX.utils.book_new();
      var ws = XLSX.utils.aoa_to_sheet([['NOMBRE'], ['EJEMPLO 1'], ['EJEMPLO 2']]);
      ws['!cols'] = [{ wch: 40 }];
      XLSX.utils.book_append_sheet(wb, ws, 'CATALOGO');
      XLSX.writeFile(wb, 'plantilla_catalogo_' + catSel + '.xlsx');
    });
    $('#cat-m-excel', catMasivo).addEventListener('click', function () { if (!cmSt.guardando) cmFile.click(); });
    cmFile.addEventListener('change', async function () {
      var f = cmFile.files && cmFile.files[0];
      cmFile.value = '';
      if (!f || !window.XLSX) return;
      try {
        var wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
        var ws = wb.Sheets[wb.SheetNames[0]];
        var rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
        var nombres = [];
        rows.forEach(function (r, idx) {
          var v = limpiar(r[0]).toUpperCase();
          if (!v) return;
          if (idx === 0 && (norm(v) === 'NOMBRE' || norm(v) === 'CLIENTE' || norm(v) === 'PROVEEDOR' || norm(v) === 'SOLICITANTE' || norm(v) === 'TIPO DE SERVICIO')) return;
          nombres.push(v);
        });
        cmTxt.value = nombres.join('\n');
        cmSt.checks = {};
        evaluarCatMasivo();
      } catch (err) { toast('bad', 'No se pudo leer el archivo', mensajeError(err)); }
    });
    cmTxt.addEventListener('input', function () { cmSt.checks = {}; evaluarCatMasivo(); });

    function evaluarCatMasivo() {
      var lineas = cmTxt.value.split(/\r?\n/).map(function (l) { return limpiar(l).toUpperCase(); }).filter(Boolean);
      var vistos = {};
      cmSt.items = [];
      lineas.forEach(function (nombre) {
        var k = norm(nombre);
        if (vistos[k]) return;
        vistos[k] = true;
        var ex = buscarEnCatalogo(catSel, nombre);
        if (ex && ex.activo) {
          cmSt.items.push({ key: k, nombre: nombre, estado: 'existe', ex: ex, similares: [] });
        } else if (ex && !ex.activo) {
          if (cmSt.checks[k] == null) cmSt.checks[k] = true;
          cmSt.items.push({ key: k, nombre: nombre, estado: 'reactivar', ex: ex, similares: [] });
        } else {
          var sim = similaresCatalogo(catSel, nombre);
          if (cmSt.checks[k] == null) cmSt.checks[k] = !sim.length;
          cmSt.items.push({ key: k, nombre: nombre, estado: sim.length ? 'similar' : 'nuevo', ex: null, similares: sim });
        }
      });

      if (!cmSt.items.length) { cmPrev.hidden = true; cmPrev.innerHTML = ''; return; }
      var oldWrap = $('.table-wrap', cmPrev);
      var prevScrollTop = oldWrap ? oldWrap.scrollTop : 0;
      var prevScrollLeft = oldWrap ? oldWrap.scrollLeft : 0;
      cmPrev.hidden = false;
      var elegidos = cmSt.items.filter(function (x) { return x.estado !== 'existe' && cmSt.checks[x.key]; });
      var seleccionables = cmSt.items.filter(function (x) { return x.estado !== 'existe'; });
      var todosMarcados = seleccionables.length > 0 && elegidos.length === seleccionables.length;
      var yaExisten = cmSt.items.filter(function (x) { return x.estado === 'existe'; }).length;
      var conSim = cmSt.items.filter(function (x) { return x.estado === 'similar'; }).length;

      cmPrev.innerHTML =
        '<div class="masivo-stats">' +
          '<span class="badge neutral">' + cmSt.items.length + ' únicos</span>' +
          '<span class="badge ok">' + elegidos.length + ' por dar de alta</span>' +
          (conSim ? '<span class="badge warn">' + conSim + ' con similares (desmarcados por seguridad)</span>' : '') +
          (yaExisten ? '<span class="badge neutral">' + yaExisten + ' ya existen</span>' : '') +
          '<span class="spacer"></span>' +
          '<button type="button" class="btn-ghost btn-sm" id="cat-m-clear">Limpiar</button>' +
          '<button type="button" class="btn-primary btn-sm" id="cat-m-save"' + (elegidos.length ? '' : ' disabled') + '>' + icon('i-check') + 'Dar de alta ' + elegidos.length + '</button>' +
        '</div>' +
        '<div class="table-wrap mt-12" style="max-height:340px;overflow:auto"><table class="grid"><thead><tr>' +
          '<th style="width:40px;text-align:center"><input type="checkbox" id="cat-m-all" title="Marcar o desmarcar todos"' + (todosMarcados ? ' checked' : '') + ' /></th><th>Nombre</th><th>Estado</th><th>Detalle</th>' +
        '</tr></thead><tbody>' +
        cmSt.items.map(function (it) {
          var badge = it.estado === 'existe' ? '<span class="badge neutral">Ya existe</span>'
            : (it.estado === 'reactivar' ? '<span class="badge info">Reactivar</span>'
            : (it.estado === 'similar' ? '<span class="badge warn">Similar existente</span>' : '<span class="badge ok">Nuevo</span>'));
          var det = it.estado === 'existe' ? '<span class="muted">Se omitirá</span>'
            : (it.estado === 'reactivar' ? '<span class="muted">Estaba desactivado; se reactivará</span>'
            : (it.estado === 'similar' ? '<span style="color:var(--warn-ink);font-size:12px">Parecidos: <b>' + it.similares.slice(0, 3).map(function (s) { return esc(s.nombre); }).join('</b>, <b>') + '</b></span>' : '<span class="muted">Listo para alta</span>'));
          var chk = it.estado === 'existe' ? '—'
            : '<input type="checkbox" data-cat-m-chk="' + esc(it.key) + '"' + (cmSt.checks[it.key] ? ' checked' : '') + ' />';
          return '<tr class="' + (it.estado === 'similar' ? 'row-warn' : '') + '">' +
            '<td style="text-align:center">' + chk + '</td><td><b>' + esc(it.nombre) + '</b></td><td>' + badge + '</td><td>' + det + '</td></tr>';
        }).join('') +
        '</tbody></table></div>';

      var newWrap = $('.table-wrap', cmPrev);
      if (newWrap) { newWrap.scrollTop = prevScrollTop; newWrap.scrollLeft = prevScrollLeft; }
      var chkAll = $('#cat-m-all', cmPrev);
      if (chkAll) chkAll.addEventListener('change', function () {
        seleccionables.forEach(function (x) { cmSt.checks[x.key] = chkAll.checked; });
        evaluarCatMasivo();
      });

      $$('[data-cat-m-chk]', cmPrev).forEach(function (c) {
        c.addEventListener('change', function () { cmSt.checks[c.dataset.catMChk] = c.checked; evaluarCatMasivo(); });
      });
      $('#cat-m-clear', cmPrev).addEventListener('click', function () { cmTxt.value = ''; cmSt.checks = {}; evaluarCatMasivo(); });
      $('#cat-m-save', cmPrev).addEventListener('click', async function () {
        if (!elegidos.length || cmSt.guardando) return;
        var conSimSel = elegidos.filter(function (x) { return x.estado === 'similar'; });
        var detalleAltas = elegidos.slice(0, 8).map(function (x) {
          return '<li><b>' + esc(x.nombre) + '</b>' + (x.similares.length ? ' <span style="color:var(--warn-ink)">(similar a: ' + esc(x.similares[0].nombre) + ')</span>' : '') + '</li>';
        }).join('') + (elegidos.length > 8 ? '<li>…y ' + (elegidos.length - 8) + ' más.</li>' : '');
        var ok = await confirmar(
          '¿Autorizar alta de ' + elegidos.length + (elegidos.length === 1 ? ' elemento' : ' elementos') + '?',
          (conSimSel.length ? '<div class="notice warn" style="margin-bottom:10px">' + icon('i-alert') + '<span><b>' + conSimSel.length + '</b> tienen nombres similares ya registrados. Verifica que no sean duplicados.</span></div>' : '') +
          '<ul style="margin:0;padding-left:18px;font-size:12.5px">' + detalleAltas + '</ul>',
          'Autorizar y dar de alta'
        );
        if (!ok) return;
        cmSt.guardando = true;
        var btn = $('#cat-m-save', cmPrev);
        cargando(btn, true, 'Guardando…');
        try {
          var nuevos = elegidos.filter(function (x) { return x.estado !== 'reactivar'; }).map(function (x) { return { nombre: x.nombre }; });
          var reactivar = elegidos.filter(function (x) { return x.estado === 'reactivar'; }).map(function (x) { return x.ex.id; });
          if (nuevos.length) {
            var r1 = await sb.from(catSel).insert(nuevos);
            if (r1.error) throw r1.error;
          }
          if (reactivar.length) {
            var r2 = await sb.from(catSel).update({ activo: true }).in('id', reactivar);
            if (r2.error) throw r2.error;
          }
          await cargarCatalogos();
          toast('ok', 'Catálogo actualizado', elegidos.length + (elegidos.length === 1 ? ' elemento dado de alta' : ' elementos dados de alta'));
          cmTxt.value = ''; cmSt.checks = {}; evaluarCatMasivo();
        } catch (err) {
          toast('bad', 'No se pudo completar el alta', mensajeError(err));
          cargando(btn, false);
        } finally {
          cmSt.guardando = false;
        }
      });
    }

    pintarCat();
  }
  // Menú lateral de Catálogos con el conteo de activos.
  function pintarLadoCat() {
    $('#cat-side').innerHTML = CATALOGOS.map(function (c) {
      var n = state.cat[c.key].filter(function (x) { return x.activo; }).length;
      return '<button type="button" role="tab" data-cat="' + c.key + '" aria-current="' + (c.key === catSel) + '"><span>' + c.titulo + '</span><span class="n">' + n + '</span></button>';
    }).join('');
  }
  // Lista del catálogo elegido.
  function pintarCat() {
    var c = CATALOGOS.filter(function (x) { return x.key === catSel; })[0];
    $('#cat-title').textContent = c.titulo;
    $('#cat-new').placeholder = 'Nuevo ' + c.singular;
    var q = norm($('#cat-q').value);
    var lista = state.cat[catSel].filter(function (x) { return !q || norm(x.nombre).indexOf(q) >= 0; })
      .sort(function (a, b) { return (b.activo - a.activo) || a.nombre.localeCompare(b.nombre); });
    $('#cat-rows').innerHTML = lista.length ? lista.map(function (x) {
      return '<li class="' + (x.activo ? '' : 'inactive') + '"><span class="name">' + esc(x.nombre) + '</span>' +
        '<button type="button" class="icon-btn sm plain" data-renombrar="' + x.id + '" title="Cambiar nombre" aria-label="Cambiar nombre de ' + esc(x.nombre) + '">' + icon('i-edit') + '</button>' +
        '<label class="switch" title="' + (x.activo ? 'Activo' : 'Inactivo') + '"><input type="checkbox" data-activo="' + x.id + '"' + (x.activo ? ' checked' : '') + ' aria-label="Activo: ' + esc(x.nombre) + '"><span></span></label></li>';
    }).join('') : '<li class="muted">Sin resultados.</li>';
  }

  /* =========================================================================
     9. CORREOS Y RESPALDO
     ========================================================================= */
  var destinatarios = [], columnasExtra = true;
  var EMAIL_RE = /^[^@\s]+@[^@\s]+\.[^@\s]+$/;
  // Pantalla Correos y respaldo (solo administrador): destinatarios y respaldo manual.
  function iniciarCorreos() {
    $('#mail-add').addEventListener('submit', async function (e) {
      e.preventDefault();
      var nombre = limpiar($('#mail-name').value), email = limpiar($('#mail-email').value).toLowerCase(), box = $('#mail-error');
      box.hidden = true;
      var msg = !nombre ? 'Escribe el nombre.' : !email ? 'Escribe el correo.' : !EMAIL_RE.test(email) ? 'El correo no es válido.' :
        destinatarios.some(function (d) { return d.email.toLowerCase() === email; }) ? 'Ese correo ya está en la lista.' : '';
      if (msg) { box.innerHTML = icon('i-alert') + '<span>' + msg + '</span>'; box.hidden = false; return; }
      var r = await sb.from('destinatarios_alerta').insert({ nombre: nombre.toUpperCase(), email: email, activo: true });
      if (r.error) { box.innerHTML = icon('i-alert') + '<span>' + esc(mensajeError(r.error)) + '</span>'; box.hidden = false; return; }
      $('#mail-name').value = ''; $('#mail-email').value = '';
      toast('ok', 'Destinatario agregado', email);
      cargarDestinatarios();
    });
    $('#mail-rows').addEventListener('change', async function (e) {
      var sw = e.target.closest('input[data-campo]'); if (!sw) return;
      var cambio = {}; cambio[sw.dataset.campo] = sw.checked;
      var r = await sb.from('destinatarios_alerta').update(cambio).eq('id', +sw.dataset.id);
      if (r.error) { sw.checked = !sw.checked; toast('bad', 'No se pudo cambiar', mensajeError(r.error)); return; }
      cargarDestinatarios();
    });
    $('#mail-rows').addEventListener('click', async function (e) {
      var b = e.target.closest('button[data-quitar]'); if (!b) return;
      var d = destinatarios.filter(function (x) { return x.id === +b.dataset.quitar; })[0];
      var ok = await confirmar('¿Quitar destinatario?', '<p class="card-hint">' + esc(d.nombre) + ' — ' + esc(d.email) + ' ya no recibirá correos.</p>', 'Quitar', true);
      if (!ok) return;
      var r = await sb.from('destinatarios_alerta').delete().eq('id', d.id).select('id');
      if (r.error || !r.data || !r.data.length) {
        // Si no hay permiso de borrar (falta correr 02_ajustes_sistema.sql), se desactiva
        r = await sb.from('destinatarios_alerta').update({ activo: false }).eq('id', d.id);
      }
      if (r.error) toast('bad', 'No se pudo quitar', mensajeError(r.error));
      cargarDestinatarios();
    });
    $('#btn-backup').addEventListener('click', descargarRespaldo);
    $('#alert-see').addEventListener('click', function () {
      setTimeout(function () {
        Q.anio = null; pintarFiltroAnios(); Q.ops = OPS.CAMBIO; $('#f-ops').value = Q.ops; $('#filters-more').hidden = false;
        pintarKpiActivo(); recargar();
      }, 0);
    });
  }
  // Traigo los destinatarios con sus interruptores de Alerta y Respaldo.
  async function cargarDestinatarios() {
    var r = await sb.from('destinatarios_alerta').select('*').order('id');
    var box = $('#mail-rows');
    if (r.error) { box.innerHTML = '<div class="card-pad muted">' + esc(mensajeError(r.error)) + '</div>'; return; }
    destinatarios = r.data;
    columnasExtra = destinatarios.length ? ('recibe_alerta' in destinatarios[0]) : columnasExtra;
    var aviso = !columnasExtra ? '<div class="card-pad" style="padding-top:0"><div class="notice warn">' + icon('i-alert') + '<span>Para elegir quién recibe la alerta y quién el respaldo, corre <b>sql/02_ajustes_sistema.sql</b> en Supabase. Mientras tanto, todos los activos reciben ambos correos.</span></div></div>' : '';
    var visibles = destinatarios.filter(function (d) { return d.activo || !columnasExtra; });
    box.innerHTML = aviso + (visibles.length ? visibles.map(function (d) {
      var sw = function (campo, txt) {
        return '<label><span class="switch"><input type="checkbox" data-campo="' + campo + '" data-id="' + d.id + '"' + (d[campo] ? ' checked' : '') + '><span></span></span>' + txt + '</label>';
      };
      return '<div class="mail-row"><div class="who"><b>' + esc(d.nombre) + '</b><span>' + esc(d.email) + '</span>' +
        (/cambiar\.com$/i.test(d.email) ? '<div class="notice warn mt-8" style="padding:6px 10px">' + icon('i-alert') + '<span>Correo de ejemplo: agrega el real y quita este.</span></div>' : '') + '</div>' +
        (columnasExtra ? sw('recibe_alerta', 'Alerta') + sw('recibe_respaldo', 'Respaldo') : sw('activo', 'Activo') + '<span></span>') +
        '<button type="button" class="icon-btn sm plain bad" data-quitar="' + d.id + '" title="Quitar" aria-label="Quitar ' + esc(d.email) + '">' + icon('i-trash') + '</button></div>';
    }).join('') : '<div class="empty"><strong>Sin destinatarios</strong>Agrega al menos un correo para recibir la alerta y el respaldo.</div>');
  }

  // Genero en el navegador el mismo Excel del respaldo de los viernes.
  async function descargarRespaldo() {
    var btn = $('#btn-backup');
    cargando(btn, true, 'Generando respaldo…');
    try {
      var datos = await traerTodo(function () { return sb.from('v_agregados').select('*').order('id'); });
      var cats = await Promise.all(CATALOGOS.map(function (c) { return sb.from(c.key).select('nombre,activo').order('nombre'); }));
      var catalogos = {};
      CATALOGOS.forEach(function (c, i) { if (cats[i].error) throw cats[i].error; catalogos[c.key] = cats[i].data; });
      var wb = window.ExcelRespaldo.libro(window.XLSX, { agregados: datos, catalogos: catalogos, generado: new Date() });
      var nombre = window.ExcelRespaldo.nombreArchivo(new Date());
      window.XLSX.writeFile(wb, nombre);
      toast('ok', 'Respaldo descargado', datos.length.toLocaleString('es-MX') + ' registros · ' + nombre);
    } catch (e) {
      toast('bad', 'No se pudo generar el respaldo', mensajeError(e));
    }
    cargando(btn, false);
  }

  /* =========================================================================
     PENDIENTES POR PROVEEDOR (todos los usuarios; única pantalla del modo vista)
     ========================================================================= */
  var PV = { lista: [], provId: null, filas: [], sel: new Set(), filtro: 'todos', anios: [], clientes: [], pedido: 0 };

  // Pantalla "Por proveedor": pendientes por proveedor, Excel concentrado y marca de solicitado.
  function iniciarProveedores() {
    var sec = $('#view-proveedores');
    sec.innerHTML =
      '<div class="pv-layout">' +
        '<div class="card pv-side">' +
          '<div class="card-pad" style="padding-bottom:10px">' +
            '<h2 class="card-title">Pendientes por proveedor</h2>' +
            '<p class="card-hint">Solo solicitudes en estatus PENDIENTE.</p>' +
            '<div class="search mt-12"><svg><use href="#i-search"/></svg><input id="pv-q" class="field" type="search" placeholder="Buscar proveedor" autocomplete="off" aria-label="Buscar proveedor"></div>' +
          '</div>' +
          '<ul class="pv-list" id="pv-list" role="listbox" aria-label="Proveedores"></ul>' +
        '</div>' +
        '<div class="card" id="pv-main"></div>' +
      '</div>';
    $('#pv-q').addEventListener('input', pintarListaProveedores);
    $('#pv-list').addEventListener('click', function (e) {
      var li = e.target.closest('li[data-id]'); if (!li) return;
      PV.provId = +li.dataset.id; PV.sel.clear(); PV.filtro = 'todos'; PV.anios = []; PV.clientes = [];
      pintarListaProveedores(); cargarProveedor();
    });
    $('#pv-main').addEventListener('click', accionProveedor);
    $('#pv-main').addEventListener('change', function (e) {
      var t = e.target;
      if (t.id === 'pv-all') { visiblesPV().forEach(function (r) { if (t.checked) PV.sel.add(r.id); else PV.sel.delete(r.id); }); pintarProveedor(); }
      else if (t.dataset.pv) { var id = +t.dataset.pv; if (t.checked) PV.sel.add(id); else PV.sel.delete(id); pintarProveedor(); }
    });
    pintarProveedorVacio();
  }

  // Traigo el conteo de pendientes por proveedor (vista v_pendientes_por_proveedor).
  async function cargarListaProveedores() {
    var r = await sb.from('v_pendientes_por_proveedor').select('*').order('pendientes', { ascending: false }).order('proveedor');
    if (r.error) {
      $('#pv-list').innerHTML = '<li class="muted" style="padding:14px 20px">' + esc(/v_pendientes_por_proveedor|PGRST|relation/i.test(r.error.message) ? 'Falta correr 04_modo_vista.sql en Supabase.' : mensajeError(r.error)) + '</li>';
      return;
    }
    PV.lista = r.data;
    pintarListaProveedores();
    if (PV.provId) cargarProveedor();
  }

  // Dibujo la lista de proveedores con pendientes, vencidos y solicitados.
  function pintarListaProveedores() {
    var q = norm(($('#pv-q') || {}).value || '');
    var lista = PV.lista.filter(function (p) { return !q || norm(p.proveedor).indexOf(q) >= 0; });
    var total = PV.lista.reduce(function (a, p) { return a + p.pendientes; }, 0);
    $('#pv-list').innerHTML = (q ? '' : '<li class="pv-total"><span>' + PV.lista.length + ' proveedores</span><b class="num">' + total + ' pendientes</b></li>') +
      (lista.length ? lista.map(function (p) {
        return '<li data-id="' + p.proveedor_id + '" role="option" aria-selected="' + (p.proveedor_id === PV.provId) + '">' +
          '<span class="pv-name">' + esc(p.proveedor) + '</span>' +
          '<span class="pv-counts"><b class="num">' + p.pendientes + '</b>' +
          (p.vencidos ? '<span class="pv-dot bad" title="' + p.vencidos + ' con más de 4 días">' + p.vencidos + '</span>' : '') +
          (p.solicitados ? '<span class="pv-dot info" title="' + p.solicitados + ' ya solicitados al proveedor">' + p.solicitados + '</span>' : '') +
          '</span></li>';
      }).join('') : '<li class="muted" style="padding:14px 20px">Sin proveedores con pendientes.</li>');
  }

  // Mensaje inicial cuando todavía no se elige proveedor.
  function pintarProveedorVacio() {
    $('#pv-main').innerHTML = '<div class="empty" style="padding:80px 20px"><strong>Elige un proveedor</strong>Verás sus agregados pendientes, podrás descargar el concentrado en Excel y marcarlos como solicitados.</div>';
  }

  // Traigo todos los pendientes del proveedor elegido.
  async function cargarProveedor() {
    var mio = ++PV.pedido;
    var r;
    try {
      r = await traerTodo(function () {
        return sb.from('v_agregados').select('*').eq('proveedor_id', PV.provId).eq('eliminado', false).eq('estatus', 'PENDIENTE')
          .order('fecha_solicitud', { ascending: true }).order('id');
      });
    } catch (e) { toast('bad', 'No se pudo consultar', mensajeError(e)); return; }
    if (mio !== PV.pedido) return;
    PV.filas = r;
    var ids = new Set(r.map(function (x) { return x.id; }));
    PV.sel.forEach(function (id) { if (!ids.has(id)) PV.sel.delete(id); });
    pintarProveedor();
  }

  // Aplico los filtros Todos / Sin solicitar / Solicitados, Año surtido (múltiple) y Cliente (múltiple).
  function visiblesPV() {
    return PV.filas.filter(function (r) {
      if (PV.filtro === 'sin' && r.solicitado_proveedor) return false;
      if (PV.filtro === 'sol' && !r.solicitado_proveedor) return false;
      if (PV.anios.length && PV.anios.indexOf(r.anio_surtido) < 0) return false;
      if (PV.clientes.length && PV.clientes.indexOf(r.cliente) < 0) return false;
      return true;
    });
  }

  // Dibujo el detalle del proveedor con su tabla y botones.
  function pintarProveedor() {
    if (!PV.provId) return pintarProveedorVacio();
    var prov = nombreDe('proveedores', PV.provId) || ((PV.lista.filter(function (p) { return p.proveedor_id === PV.provId; })[0] || {}).proveedor) || '';
    var vis = visiblesPV();
    var nSol = PV.filas.filter(function (r) { return r.solicitado_proveedor; }).length;
    var nVen = PV.filas.filter(function (r) { return r.estatus_operaciones === OPS.CAMBIO; }).length;
    var nSel = PV.sel.size;
    var enVista = vis.filter(function (r) { return PV.sel.has(r.id); }).length;
    var wrapPrev = $('#pv-main .table-wrap'), scrollPrev = wrapPrev ? wrapPrev.scrollTop : 0;
    var chip = function (k, t, n) { return '<button type="button" class="pv-chip" data-filtro="' + k + '" aria-pressed="' + (PV.filtro === k) + '">' + t + ' <span class="num">' + n + '</span></button>'; };

    var aniosPv = Array.from(new Set(PV.filas.map(function (r) { return r.anio_surtido; }).filter(Boolean))).sort(function (a, b) { return b - a; });
    var clisPv = Array.from(new Set(PV.filas.map(function (r) { return r.cliente; }).filter(Boolean))).sort();

    $('#pv-main').innerHTML =
      '<div class="card-pad">' +
        '<div class="card-head"><div style="min-width:0"><h2 class="card-title">' + esc(prov) + '</h2>' +
          '<p class="card-hint"><b class="num">' + PV.filas.length + '</b> pendientes · <span style="color:var(--bad-ink)">' + nVen + ' con más de 4 días</span> · ' + nSol + ' solicitados al proveedor</p></div>' +
          '<button type="button" class="btn-primary" data-pv-a="excel"' + (PV.filas.length ? '' : ' disabled') + '>' + icon('i-download') + 'Descargar Excel para el proveedor</button></div>' +
        '<div class="toolbar mt-16">' +
          chip('todos', 'Todos', PV.filas.length) + chip('sin', 'Sin solicitar', PV.filas.length - nSol) + chip('sol', 'Solicitados', nSol) +
          '<div class="combo" id="pv-anio" style="min-width:155px"></div>' +
          '<div class="combo" id="pv-cli" style="min-width:190px"></div>' +
          '<span class="grow"></span>' +
          (nSel ? '<span class="sel-bar"><span>' + nSel + (nSel === 1 ? ' seleccionado' : ' seleccionados') + '</span>' +
            '<button type="button" class="btn-primary" data-pv-a="marcar">' + icon('i-check') + 'Marcar solicitado</button>' +
            '<button type="button" class="btn-ghost btn-sm" data-pv-a="desmarcar">Quitar marca</button>' +
            '<button type="button" class="icon-btn sm plain" data-pv-a="copiar" title="Copiar para correo" aria-label="Copiar para correo">' + icon('i-copy') + '</button>' +
            '<button type="button" class="icon-btn sm plain" data-pv-a="limpiar" title="Quitar selección" aria-label="Quitar selección">' + icon('i-x') + '</button></span>' : '') +
        '</div>' +
      '</div>' +
      '<div class="table-wrap" style="max-height:calc(100vh - 300px)">' +
        '<table class="grid"><thead><tr>' +
          '<th class="c-sel"><input type="checkbox" id="pv-all" aria-label="Seleccionar todos"' + (vis.length && enVista === vis.length ? ' checked' : '') + '></th>' +
          '<th>Año surtido</th><th>Contrarrecibo</th><th>ID Ticket</th><th>NUR</th><th>CPT</th><th>Descripción</th><th>Tipo de servicio</th><th>Cliente</th><th>Fecha solicitud</th><th>Días</th><th>Solicitado al proveedor</th>' +
        '</tr></thead><tbody>' +
        (vis.length ? vis.map(function (r) {
          var marcado = PV.sel.has(r.id);
          return '<tr class="' + (marcado ? 'is-selected' : '') + '">' +
            '<td class="c-sel"><input type="checkbox" data-pv="' + r.id + '"' + (marcado ? ' checked' : '') + ' aria-label="Seleccionar NUR ' + esc(r.nur) + '"></td>' +
            '<td class="c-num">' + esc(r.anio_surtido || '—') + '</td><td class="c-num">' + esc(r.contrarrecibo || '') + '</td><td class="c-num">' + esc(r.id_ticket || '—') + '</td><td class="c-nur">' + esc(r.nur) + '</td><td class="c-num">' + esc(r.cpt) + '</td>' +
            '<td class="c-desc">' + esc(r.descripcion) + '</td><td>' + esc(r.tipo_servicio) + '</td><td>' + esc(r.cliente) + '</td>' +
            '<td class="c-date">' + isoADMY(r.fecha_solicitud) + '</td>' +
            '<td>' + badgeOps(r.estatus_operaciones, null).replace(/>(En tiempo|Cambio de estatus)</, '>' + r.dias_transcurridos + (r.dias_transcurridos === 1 ? ' día' : ' días') + '<') + '</td>' +
            '<td>' + (r.solicitado_proveedor ? '<span class="badge info">Solicitado</span><div class="days">' + esc(fechaHora(r.solicitado_en)) + (r.solicitado_por ? ' · ' + esc(r.solicitado_por) : '') + '</div>' : '<span class="muted">—</span>') + '</td></tr>';
        }).join('') : '<tr><td colspan="12"><div class="empty"><strong>Sin registros en este filtro</strong></div></td></tr>') +
        '</tbody></table></div>';
    var all = $('#pv-all'); if (all) all.indeterminate = enVista > 0 && enVista < vis.length;
    var wrapNuevo = $('#pv-main .table-wrap'); if (wrapNuevo) wrapNuevo.scrollTop = scrollPrev;
    ComboMulti($('#pv-anio'), {
      items: aniosPv.map(function (a) { return { id: a, nombre: String(a), activo: true }; }),
      emptyLabel: 'Todos los años',
      value: PV.anios,
      onChange: function (v) { PV.anios = v; pintarProveedor(); }
    });
    ComboMulti($('#pv-cli'), {
      items: clisPv.map(function (c) { return { id: c, nombre: c, activo: true }; }),
      emptyLabel: 'Todos los clientes',
      value: PV.clientes,
      onChange: function (v) { PV.clientes = v; pintarProveedor(); }
    });
  }

  // Marco o quito "Solicitado al proveedor" con la función de la base marcar_solicitado (lo único que puede cambiar un usuario de vista).
  async function marcarSolicitado(ids, valor) {
    var r = await sb.rpc('marcar_solicitado', { p_ids: ids, p_valor: valor });
    if (r.error) { toast('bad', 'No se pudo actualizar', mensajeError(r.error)); return false; }
    toast('ok', valor ? 'Marcados como solicitados al proveedor' : 'Marca quitada', (r.data || 0) + ' registro' + (r.data === 1 ? '' : 's'));
    PV.sel.clear();
    state.consultaSucia = true;
    await cargarListaProveedores();
    return true;
  }

  // Botones de la pantalla Por proveedor: Excel, marcar, quitar marca, copiar.
  async function accionProveedor(e) {
    var f = e.target.closest('[data-filtro]');
    if (f) { PV.filtro = f.dataset.filtro; pintarProveedor(); return; }
    var b = e.target.closest('[data-pv-a]'); if (!b) return;
    var a = b.dataset.pvA;
    var seleccionados = PV.filas.filter(function (r) { return PV.sel.has(r.id); });
    if (a === 'limpiar') { PV.sel.clear(); pintarProveedor(); }
    else if (a === 'copiar') copiarParaCorreo(seleccionados);
    else if (a === 'marcar') marcarSolicitado(seleccionados.map(function (r) { return r.id; }), true);
    else if (a === 'desmarcar') {
      var ok = await confirmar('¿Quitar la marca?', '<p class="card-hint">' + seleccionados.length + ' registro(s) dejarán de aparecer como solicitados al proveedor.</p>', 'Quitar marca');
      if (ok) marcarSolicitado(seleccionados.map(function (r) { return r.id; }), false);
    } else if (a === 'excel') {
      // Se descarga lo seleccionado, o todos los pendientes si no hay selección
      var filas = seleccionados.length ? seleccionados : PV.filas;
      var prov = nombreDe('proveedores', PV.provId);
      var wb = window.ExcelRespaldo.concentradoProveedor(window.XLSX, prov, filas, new Date());
      window.XLSX.writeFile(wb, window.ExcelRespaldo.nombreConcentrado(prov, new Date()));
      toast('ok', 'Excel descargado', filas.length + ' pendientes de ' + prov);
      var porMarcar = filas.filter(function (r) { return !r.solicitado_proveedor; });
      if (porMarcar.length) {
        var si = await confirmar('¿Marcar como solicitados?', '<p class="card-hint">Si ya vas a enviar este Excel al proveedor, puedo marcar los <b>' + porMarcar.length + '</b> registros como <b>Solicitado al proveedor</b>.</p>', 'Sí, marcarlos');
        if (si) marcarSolicitado(porMarcar.map(function (r) { return r.id; }), true);
      }
    }
  }

  // Estilos de esta pantalla
  (function () {
    var st = document.createElement('style');
    st.textContent =
      '.pv-layout{display:grid;grid-template-columns:320px minmax(0,1fr);gap:16px;align-items:start}' +
      '@media (max-width:900px){.pv-layout{grid-template-columns:1fr}}' +
      '.pv-layout>*{min-width:0}' +
      '.pv-list{list-style:none;margin:0;padding:4px 6px 8px;max-height:calc(100vh - 240px);overflow-y:auto}' +
      '.pv-list li[data-id]{display:flex;align-items:center;gap:10px;padding:9px 12px;border-radius:10px;cursor:pointer;font-size:13px}' +
      '.pv-list li[data-id]:hover{background:var(--hover)}' +
      '.pv-list li[aria-selected="true"]{background:var(--accent-soft);color:var(--accent-ink)}' +
      '.pv-name{flex:1;min-width:0;font-weight:550;line-height:1.3}' +
      '.pv-counts{display:flex;align-items:center;gap:5px;flex-shrink:0}' +
      '.pv-counts b{font-size:14px;min-width:22px;text-align:right}' +
      '.pv-dot{font-size:10.5px;font-weight:700;padding:1px 6px;border-radius:99px;font-variant-numeric:tabular-nums}' +
      '.pv-dot.bad{background:var(--bad-soft);color:var(--bad-ink)}.pv-dot.info{background:var(--info-soft);color:var(--info-ink)}' +
      '.pv-total{display:flex;justify-content:space-between;padding:6px 12px 10px;font-size:12px;color:var(--muted);border-bottom:1px solid var(--line);margin-bottom:4px}' +
      '.pv-chip{padding:6px 12px;border-radius:99px;border:1px solid var(--field-line);font-size:12.5px;font-weight:600;color:var(--muted)}' +
      '.pv-chip[aria-pressed="true"]{border-color:var(--accent-hi);background:var(--accent-soft);color:var(--accent-ink)}' +
      '.pv-chip span{margin-left:4px;opacity:.8}';
    document.head.appendChild(st);
  })();

  /* ---------- Carga masiva desde Excel ---------- */
  var MASIVO_MAP = {
    'ANO SURTIDO': 'anio_surtido', 'ANIO SURTIDO': 'anio_surtido', 'ANO': 'anio_surtido',
    'MES SURTIDO': 'mes_surtido', 'MES': 'mes_surtido',
    'ID TICKET': 'id_ticket', 'TICKET': 'id_ticket', 'NO TICKET': 'id_ticket', 'NUMERO DE TICKET': 'id_ticket',
    'CLIENTE': 'cliente',
    'PROVEEDOR': 'proveedor',
    'CONTRARRECIBO': 'contrarrecibo',
    'NUR': 'nur',
    'CPT': 'cpt',
    'DESCRIPCION': 'descripcion',
    'TIPO DE SERVICIO': 'tipo_servicio', 'TIPO SERVICIO': 'tipo_servicio', 'TIPO': 'tipo_servicio',
    'SOLICITANTE': 'solicitante',
    'FECHA SOLICITUD': 'fecha_solicitud', 'FECHA DE SOLICITUD': 'fecha_solicitud',
    'FECHA DE CARGA': 'fecha_carga', 'FECHA CARGA': 'fecha_carga',
    'ESTATUS': 'estatus',
    'NOTAS': 'notas'
  };

  function descargarPlantillaMasiva() {
    if (!window.XLSX) { toast('bad', 'No se cargó la librería de Excel'); return; }
    var enc = ['CLIENTE', 'PROVEEDOR', 'CONTRARRECIBO', 'NUR', 'CPT', 'DESCRIPCION', 'TIPO DE SERVICIO', 'FECHA SOLICITUD', 'FECHA DE CARGA', 'ESTATUS', 'NOTAS', 'AÑO SURTIDO', 'MES SURTIDO', 'ID TICKET'];
    var ejemplo = [
      { t: 's', v: (state.cat.clientes[0] && state.cat.clientes[0].nombre) || 'EJEMPLO CLIENTE' },
      { t: 's', v: (state.cat.proveedores[0] && state.cat.proveedores[0].nombre) || 'EJEMPLO PROVEEDOR' },
      { t: 's', v: '12345' },
      { t: 's', v: '987654321' },
      { t: 's', v: '70450' },
      { t: 's', v: state.catalogoCPT ? '' : 'TOMOGRAFIA DE CRANEO' },
      { t: 's', v: state.catalogoCPT ? '' : ((state.cat.tipos_servicio[0] && state.cat.tipos_servicio[0].nombre) || 'IMAGENOLOGIA') },
      { t: 's', v: isoADMY(hoyISO()) },
      { t: 's', v: '' },
      { t: 's', v: 'PENDIENTE' },
      { t: 's', v: '' },
      { t: 'n', v: anioActual() },
      { t: 's', v: nombreMes(+hoyISO().slice(5, 7)) },
      { t: 's', v: 'TCK-001' }
    ];
    var wb = XLSX.utils.book_new();
    var ws = XLSX.utils.aoa_to_sheet([enc]);
    ejemplo.forEach(function (c, i) { ws[XLSX.utils.encode_cell({ r: 1, c: i })] = c; });
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: 1, c: enc.length - 1 } });
    ws['!cols'] = [22, 32, 16, 16, 14, 42, 22, 16, 16, 18, 28, 13, 14, 16].map(function (w) { return { wch: w }; });
    XLSX.utils.book_append_sheet(wb, ws, 'PLANTILLA');

    var inst = [
      ['INSTRUCCIONES PARA CARGA MASIVA'],
      ['1. Obligatorios: AÑO SURTIDO, CLIENTE, PROVEEDOR, CONTRARRECIBO (solo números), NUR (solo números), CPT e ID TICKET.'],
      [state.catalogoCPT
        ? '2. El catálogo de CPT está activo: DESCRIPCION y TIPO DE SERVICIO se llenan automáticamente si dejas esas columnas vacías.'
        : '2. DESCRIPCION y TIPO DE SERVICIO son obligatorios.'],
      ['3. El SOLICITANTE se toma automáticamente del usuario con el que iniciaste sesión.'],
      ['4. Opcionales: FECHA SOLICITUD (si va vacía toma la fecha actual), FECHA DE CARGA (dd/mm/aaaa), ESTATUS (PENDIENTE o ACLARACIÓN SERVICIO NO BRINDADO) y NOTAS.'],
      ['5. Si capturas FECHA DE CARGA, el estatus pasa automáticamente a CARGADO.'],
      ['6. Borra o reemplaza la fila 2 de ejemplo antes de subir tu archivo.']
    ];
    var wsInst = XLSX.utils.aoa_to_sheet(inst);
    wsInst['!cols'] = [{ wch: 110 }];
    XLSX.utils.book_append_sheet(wb, wsInst, 'INSTRUCCIONES');
    XLSX.writeFile(wb, 'plantilla_carga_masiva_agregados.xlsx');
  }

  function celdaTextoExcel(cell) {
    if (!cell || cell.v == null) return '';
    if (cell.t === 'n') return Number.isInteger(cell.v) ? String(cell.v) : limpiar(cell.w || String(cell.v));
    return limpiar(cell.v);
  }

  function parseMesExcel(txt) {
    var s = norm(txt);
    if (!s) return null;
    if (/^\d+$/.test(s)) {
      var n = +s;
      return (n >= 1 && n <= 12) ? n : 'invalid';
    }
    var idx = MESES.findIndex(function (m) { return norm(m) === s || norm(m).slice(0, 3) === s.slice(0, 3) && s.length >= 3; });
    return idx >= 0 ? (idx + 1) : 'invalid';
  }

  function celdaFechaExcel(cell) {
    if (!cell || cell.v == null || cell.v === '') return null;
    if (cell.t === 'n') {
      var dt = new Date(Date.UTC(1899, 11, 30) + Math.round(cell.v) * 86400000);
      var y = dt.getUTCFullYear(), m = dt.getUTCMonth() + 1, d = dt.getUTCDate();
      if (y < 2000 || y > 2100 || !isoValida(y, m, d)) return 'invalid';
      return aISO(y, m, d);
    }
    var s = limpiar(cell.w || cell.v);
    if (!s) return null;
    var iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (iso) {
      var yy = +iso[1], mm = +iso[2], dd = +iso[3];
      return (yy >= 2000 && yy <= 2100 && isoValida(yy, mm, dd)) ? aISO(yy, mm, dd) : 'invalid';
    }
    return dmyAISO(s);
  }

  function buscarEnCatalogo(cat, nombre) {
    var n = norm(nombre);
    if (!n) return null;
    return state.cat[cat].filter(function (x) { return norm(x.nombre) === n; })[0] || null;
  }

  // Directorio de equivalencias entre razón social y nombre comercial de proveedores.
  var DIRECTORIO_PROVEEDORES = [
    ['CRISTA ELSA HERNANDEZ JUAREZ', 'FARMACIAS AGUASCALIENTES'],
    ['COMERCIALIZADORA FARMACEUTICA DEL SURESTE SA DE CV', 'FARMATODO'],
    ['SERVICIOS Y SUMINISTROS YENED', 'MEDIKAL'],
    ['ALMA ROSA MARTINEZ VALENCIA', 'FARMACIAS MV'],
    ['ILIANA ALINE CUEVAS RAMIREZ', 'REFORMA DE OAXACA'],
    ['ILSE GABRIELA VAZQUEZ MARTINEZ', 'FARMACIAS GABBY'],
    ['BEACON,HEALTHANDTECHNOLOGYSOLUTIONS SA DE CV', 'BUSCAMED'],
    ['HIGH TRADE BUSINESS MEXICO SA DE CV', 'HTBMEXT'],
    ['KLYNS FARMACIAS SA DE CV', 'KLYNS'],
    ['PREVIMED HIGH QUALITY S.A. DE C.V.', 'PREVIMED'],
    ['TRATAMIENTOS INDIVIDUALIZADOS SA DE CV', 'INTEGRAMED'],
    ['ACESO DISTRIBUIDORA DE MEDICAMENTOS SA DE CV', 'ACESO SAD'],
    ['JUAN DAVID DIAZ BARRIGA', 'FARMACIA UNION'],
    ['PHARMA AMBE SA DE CV', 'MASPHARMA'],
    ['FARMACON SA DE CV', 'YZA'],
    ['DISTRIBUIDORA FARMACEUTICA STA. MARIA SA DE CV', 'FARMACIA STA MARIA'],
    ['FARMACIAS VALLARTA SA DE CV', 'FARMACIA VALLARTA'],
    ['JUAN DARIO CALDERON VALDIVIA', 'FARMACIA SAN LORENZO'],
    ['CONCEPCION GORDILLO MENDEZ', 'FARMACIAS ESPECIALIZADAS TAPACHULA'],
    ['PABLO ESTEBAN ORTIZ DE LA MAZA', 'PROLIFE'],
    ['OPERADOR DE FARMACIAS AF DEL CENTRO SD', 'FARMACIAS FLEMING'],
    ['ATMAN KARIME KURI LOPEZ', 'LIBANO'],
    ['FARMACÉUTICOS VIDA SA DE CV', 'FARMACIA MAYPO'],
    ['AURELIO CASTELAN ORTEGA', 'FARMACIA POR TU SALUD'],
    ['SANDRA AGUILERA GONZALEZ', 'FARMA TX'],
    ['DISTRIBUIDORA DE INSUMOS Y MEDICAMENTOS ESPECIALIZADOS DE PUEBLA', 'PHARMACENTER'],
    ['OSCAR BECERRA', 'SEGURIDAD Y SALUD DEL BAJIO'],
    ['PRODUCTOS Y SERVICIOS MEDICOS EN RED SA DE CV', 'FARMARED'],
    ['JOSE ANGEL SANCHEZ TRUJILLO', 'FARMACIAS AIO']
  ];

  function equivalentesProveedor(nombre) {
    var c = compact(nombre);
    if (!c) return [];
    var out = [];
    DIRECTORIO_PROVEEDORES.forEach(function (par) {
      var a = compact(par[0]), b = compact(par[1]);
      if (a === c || (c.length >= 4 && (a.indexOf(c) >= 0 || c.indexOf(a) >= 0))) out.push(par[1]);
      if (b === c || (c.length >= 4 && (b.indexOf(c) >= 0 || c.indexOf(b) >= 0))) out.push(par[0]);
    });
    return out;
  }

  function similaresCatalogo(cat, nombre) {
    var c = compact(nombre);
    if (c.length < 2) return [];
    var k = claves(nombre);
    var vistos = {};
    var res = [];
    function palabraParecida(w1, w2) {
      if (w1 === w2) return true;
      if (w1.length >= 4 && w2.length >= 4) {
        if (w1.indexOf(w2) >= 0 || w2.indexOf(w1) >= 0) return true;
        if (lev(w1, w2) <= (Math.min(w1.length, w2.length) >= 6 ? 2 : 1)) return true;
      }
      return false;
    }
    function agregar(lista) {
      lista.forEach(function (x) {
        if (!x.activo || vistos[x.id]) return;
        vistos[x.id] = true;
        res.push(x);
      });
    }
    if (cat === 'proveedores') {
      var eqs = equivalentesProveedor(nombre).map(compact);
      if (eqs.length) {
        agregar(state.cat.proveedores.filter(function (x) {
          var ox = compact(x.nombre);
          return eqs.some(function (eq) { return ox === eq || ox.indexOf(eq) >= 0 || eq.indexOf(ox) >= 0; });
        }));
      }
    }
    agregar(parecidos(cat, nombre));
    agregar(state.cat[cat].filter(function (x) {
      if (!x.activo) return false;
      var o = compact(x.nombre);
      if (c.length >= 3 && (o.indexOf(c) >= 0 || c.indexOf(o) >= 0)) return true;
      var kx = claves(x.nombre);
      return k.some(function (w1) { return kx.some(function (w2) { return palabraParecida(w1, w2); }); });
    }));
    return res;
  }

  function iniciarMasivo() {
    var wrap = $('#masivo-wrap');
    if (!wrap) return;
    wrap.innerHTML =
      '<div class="toolbar" style="margin-bottom:14px">' +
        '<button type="button" class="btn-ghost btn-sm" id="masivo-tpl">' + icon('i-download') + 'Descargar plantilla Excel</button>' +
        '<span class="card-hint">También puedes subir un Excel exportado con las columnas estándar (CLIENTE, PROVEEDOR, CONTRARRECIBO, NUR, CPT, SOLICITANTE, FECHA SOLICITUD…).</span>' +
      '</div>' +
      '<div class="dropzone" id="masivo-drop" tabindex="0" role="button" aria-label="Seleccionar archivo Excel">' +
        icon('i-upload') +
        '<b>Haz clic o arrastra aquí tu archivo Excel (.xlsx, .xls, .csv)</b>' +
        '<span>Se validarán todas las filas antes de guardar en la base de datos.</span>' +
        '<input type="file" id="masivo-file" accept=".xlsx,.xls,.csv" hidden />' +
      '</div>' +
      '<div id="masivo-preview" class="mt-16" hidden></div>';

    var st = {
      nombreArchivo: '', crudas: [], evaluadas: [], cptMap: {}, nurExistentes: {},
      mapeoCat: { clientes: {}, proveedores: {}, solicitantes: {}, tipos_servicio: {} },
      cptEleccion: {}, omitidas: {}, filtroPrev: 'todas',
      importando: false
    };
    var inp = $('#masivo-file', wrap), drop = $('#masivo-drop', wrap), prev = $('#masivo-preview', wrap);

    $('#masivo-tpl', wrap).addEventListener('click', descargarPlantillaMasiva);
    drop.addEventListener('click', function () { if (!st.importando) inp.click(); });
    drop.addEventListener('keydown', function (e) { if ((e.key === 'Enter' || e.key === ' ') && !st.importando) { e.preventDefault(); inp.click(); } });
    drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('is-drag'); });
    drop.addEventListener('dragleave', function () { drop.classList.remove('is-drag'); });
    drop.addEventListener('drop', function (e) {
      e.preventDefault(); drop.classList.remove('is-drag');
      if (!st.importando && e.dataTransfer.files && e.dataTransfer.files[0]) leerArchivo(e.dataTransfer.files[0]);
    });
    inp.addEventListener('change', function () {
      if (inp.files && inp.files[0]) leerArchivo(inp.files[0]);
      inp.value = '';
    });

    async function leerArchivo(file) {
      if (!window.XLSX) { toast('bad', 'No se cargó la librería de Excel'); return; }
      st.nombreArchivo = file.name;
      prev.hidden = false;
      prev.innerHTML = '<div class="notice info"><span class="spinner" style="width:14px;height:14px"></span><span>Leyendo y validando <b>' + esc(file.name) + '</b>…</span></div>';
      try {
        var buf = await file.arrayBuffer();
        var wb = XLSX.read(buf, { type: 'array', cellDates: false });
        var hojaNombre = wb.SheetNames.filter(function (n) { return norm(n) === 'PLANTILLA' || /^AGREGADOS/.test(norm(n)); })[0] || wb.SheetNames[0];
        var ws = wb.Sheets[hojaNombre];
        if (!ws || !ws['!ref']) throw new Error('La hoja está vacía.');
        var rng = XLSX.utils.decode_range(ws['!ref']);
        var cols = {};
        for (var c = rng.s.c; c <= rng.e.c; c++) {
          var hCell = ws[XLSX.utils.encode_cell({ r: rng.s.r, c: c })];
          var hKey = MASIVO_MAP[norm(celdaTextoExcel(hCell))];
          if (hKey && cols[hKey] == null) cols[hKey] = c;
        }
        var reqCols = ['anio_surtido', 'cliente', 'proveedor', 'contrarrecibo', 'nur', 'cpt', 'id_ticket'];
        var faltanCols = reqCols.filter(function (k) { return cols[k] == null; });
        if (faltanCols.length) {
          throw new Error('Faltan columnas obligatorias en la fila 1: ' + faltanCols.join(', ').toUpperCase() + '. Descarga la plantilla para ver el formato exacto.');
        }

        var filas = [];
        for (var r = rng.s.r + 1; r <= rng.e.r; r++) {
          var celda = function (k) { return cols[k] == null ? null : ws[XLSX.utils.encode_cell({ r: r, c: cols[k] })]; };
          var raw = {
            filaExcel: r + 1,
            anio: celdaTextoExcel(celda('anio_surtido')),
            mes: parseMesExcel(celdaTextoExcel(celda('mes_surtido'))),
            cliente: celdaTextoExcel(celda('cliente')).toUpperCase(),
            proveedor: celdaTextoExcel(celda('proveedor')).toUpperCase(),
            contrarrecibo: celdaTextoExcel(celda('contrarrecibo')),
            nur: celdaTextoExcel(celda('nur')),
            cpt: celdaTextoExcel(celda('cpt')).toUpperCase(),
            descripcion: celdaTextoExcel(celda('descripcion')).toUpperCase(),
            tipo_servicio: celdaTextoExcel(celda('tipo_servicio')).toUpperCase(),
            fecha_solicitud: celdaFechaExcel(celda('fecha_solicitud')),
            fecha_carga: celdaFechaExcel(celda('fecha_carga')),
            estatus: norm(celdaTextoExcel(celda('estatus'))),
            id_ticket: celdaTextoExcel(celda('id_ticket')).toUpperCase(),
            notas: celdaTextoExcel(celda('notas'))
          };
          var vacia = !raw.anio && !raw.cliente && !raw.proveedor && !raw.contrarrecibo && !raw.nur && !raw.cpt && !raw.fecha_solicitud;
          if (!vacia) filas.push(raw);
        }
        if (!filas.length) throw new Error('No se encontraron filas con datos debajo de los encabezados.');

        st.crudas = filas;
        st.mapeoCat = { clientes: {}, proveedores: {}, solicitantes: {}, tipos_servicio: {} };
        st.cptEleccion = {};
        st.omitidas = {};
        st.filtroPrev = 'todas';
        await consultarReferencias(filas);
        evaluarYMostrar();
      } catch (e) {
        prev.innerHTML = '<div class="notice bad">' + icon('i-alert') + '<span><b>No se pudo leer el archivo.</b> ' + esc(e.message || e) + '</span></div>';
      }
    }

    async function consultarReferencias(filas) {
      st.cptMap = {};
      st.nurExistentes = {};
      var i, chunk;

      if (state.catalogoCPT) {
        var cpts = Array.from(new Set(filas.map(function (f) { return f.cpt; }).filter(Boolean)));
        var sinCat = [];
        for (i = 0; i < cpts.length; i += 100) {
          chunk = cpts.slice(i, i + 100);
          var rc = await sb.from('catalogo_procedimientos').select('cpt,descripcion,tipo_servicio,status').in('cpt', chunk);
          if (rc.error) throw rc.error;
          rc.data.forEach(function (x) {
            var k = limpiar(x.cpt).toUpperCase();
            if (!st.cptMap[k]) st.cptMap[k] = { hab: [], total: 0 };
            st.cptMap[k].total++;
            if (x.status === 'Habilitado') {
              var ya = st.cptMap[k].hab.some(function (y) { return norm(y.descripcion) === norm(x.descripcion) && norm(y.tipo_servicio) === norm(x.tipo_servicio); });
              if (!ya) st.cptMap[k].hab.push(x);
            }
          });
        }
        sinCat = cpts.filter(function (c) { return !st.cptMap[c] || !st.cptMap[c].total; });
        for (i = 0; i < sinCat.length; i += 100) {
          chunk = sinCat.slice(i, i + 100);
          var rh = await sb.from('agregados').select('cpt,descripcion,tipo_servicio_id').in('cpt', chunk).order('created_at', { ascending: false });
          if (!rh.error && rh.data) {
            rh.data.forEach(function (x) {
              var k = limpiar(x.cpt).toUpperCase();
              if (!st.cptMap[k]) st.cptMap[k] = { hab: [{ descripcion: x.descripcion, tipo_servicio: nombreDe('tipos_servicio', x.tipo_servicio_id) }], total: 1, historial: true };
            });
          }
        }
      }

      var nurs = Array.from(new Set(filas.map(function (f) { return f.nur; }).filter(function (n) { return /^\d+$/.test(n); })));
      for (i = 0; i < nurs.length; i += 100) {
        chunk = nurs.slice(i, i + 100);
        var rn = await sb.from('v_agregados').select('id,nur,cpt,descripcion,proveedor,fecha_solicitud').in('nur', chunk).eq('eliminado', false);
        if (!rn.error && rn.data) rn.data.forEach(function (x) {
          if (!st.nurExistentes[x.nur]) st.nurExistentes[x.nur] = [];
          st.nurExistentes[x.nur].push(x);
        });
      }
    }

    function evaluarYMostrar() {
      var hoy = hoyISO();
      var nursArchivoFilas = {};
      st.crudas.forEach(function (f) {
        if (!f.nur || st.omitidas[f.filaExcel]) return;
        if (!nursArchivoFilas[f.nur]) nursArchivoFilas[f.nur] = [];
        nursArchivoFilas[f.nur].push(f.filaExcel);
      });

      var nuevosCat = { clientes: {}, proveedores: {}, solicitantes: {}, tipos_servicio: {} };
      var homologMap = {};
      var homologList = [];
      var cptMultiList = [];
      st.evaluadas = st.crudas.map(function (f) {
        var omitida = !!st.omitidas[f.filaExcel];
        var errs = [];
        var warns = [];
        var anio = f.anio ? +f.anio : null;
        if (!f.anio) errs.push('Falta año surtido');
        else if (!Number.isInteger(anio) || anio < 2000 || anio > 2100) errs.push('Año surtido inválido');

        var desc = f.descripcion;
        var tipoNom = f.tipo_servicio;
        var cptNota = '';
        if (state.catalogoCPT && f.cpt) {
          var infoCpt = st.cptMap[f.cpt];
          if (esTipoFarmacia(tipoNom) && desc) {
            cptNota = 'Medicamento / sin catálogo CPT';
          } else if (!infoCpt || !infoCpt.total) {
            if (!desc || !tipoNom) errs.push('CPT no existe en catálogo: incluye Descripción y Tipo de servicio');
            else cptNota = 'Captura manual (sin catálogo CPT)';
          } else if (!infoCpt.hab.length) {
            errs.push('CPT deshabilitado en catálogo');
          } else if (infoCpt.hab.length === 1) {
            if (infoCpt.historial && desc && tipoNom) {
              cptNota = 'Captura manual (sin catálogo CPT)';
            } else {
              desc = limpiar(infoCpt.hab[0].descripcion).toUpperCase();
              tipoNom = limpiar(infoCpt.hab[0].tipo_servicio).toUpperCase();
              cptNota = infoCpt.historial ? 'CPT tomado de historial' : 'CPT verificado en catálogo';
            }
          } else {
            var idxEl = st.cptEleccion[f.filaExcel];
            var elegida = idxEl != null ? infoCpt.hab[idxEl] : null;
            if (elegida) {
              desc = limpiar(elegida.descripcion).toUpperCase();
              tipoNom = limpiar(elegida.tipo_servicio).toUpperCase();
              cptNota = 'CPT elegido del catálogo';
              cptMultiList.push({ filaExcel: f.filaExcel, cpt: f.cpt, opciones: infoCpt.hab, elegidaIdx: idxEl });
            } else {
              var match = infoCpt.hab.filter(function (o) {
                return (!desc || norm(o.descripcion) === norm(desc)) && (!tipoNom || norm(o.tipo_servicio) === norm(tipoNom));
              });
              if (match.length === 1) {
                desc = limpiar(match[0].descripcion).toUpperCase();
                tipoNom = limpiar(match[0].tipo_servicio).toUpperCase();
                cptNota = 'CPT verificado en catálogo';
              } else {
                errs.push('CPT con ' + infoCpt.hab.length + ' opciones: elige una arriba');
                cptMultiList.push({ filaExcel: f.filaExcel, cpt: f.cpt, opciones: infoCpt.hab, elegidaIdx: null });
              }
            }
          }
        }

        function resolverCat(catKey, nombreVal, etiqueta) {
          if (!nombreVal) { errs.push('Falta ' + etiqueta); return { id: null, nombre: '' }; }
          var item = buscarEnCatalogo(catKey, nombreVal);
          if (item && item.activo) return { id: item.id, nombre: item.nombre };

          var keyNorm = norm(nombreVal);
          var hk = catKey + '::' + keyNorm;
          if (!homologMap[hk]) {
            homologMap[hk] = {
              catKey: catKey,
              etiqueta: etiqueta,
              nombreVal: nombreVal,
              keyNorm: keyNorm,
              inactivo: !!(item && !item.activo),
              count: 0,
              similares: similaresCatalogo(catKey, nombreVal)
            };
            homologList.push(homologMap[hk]);
          }
          homologMap[hk].count++;

          var eleccion = st.mapeoCat[catKey][keyNorm];
          if (eleccion === '__NEW__') {
            nuevosCat[catKey][keyNorm] = nombreVal;
            return { id: '__NEW__:' + nombreVal, nombre: nombreVal + ' (Nuevo)' };
          }
          if (eleccion != null && state.byId[catKey][eleccion]) {
            return { id: +eleccion, nombre: state.byId[catKey][eleccion].nombre };
          }

          if (homologMap[hk].similares.length) {
            errs.push(etiqueta + ' "' + nombreVal + '" no coincide (hay similares registrados)');
          } else if (item && !item.activo) {
            errs.push(etiqueta + ' desactivado ("' + nombreVal + '")');
          } else {
            errs.push(etiqueta + ' no existe en catálogo ("' + nombreVal + '")');
          }
          return { id: null, nombre: nombreVal };
        }

        var cRes = resolverCat('clientes', f.cliente, 'Cliente');
        var pRes = resolverCat('proveedores', f.proveedor, 'Proveedor');
        var solNombre = nombreUsuarioActual();
        var tRes = resolverCat('tipos_servicio', tipoNom, 'Tipo de servicio');
        var esFarm = esTipoFarmacia(tRes.nombre || tipoNom);
        if (f.mes === 'invalid' && esFarm) {
          errs.push('Mes surtido inválido (usa 1–12 o nombre del mes)');
        }

        if (!f.contrarrecibo) errs.push('Falta contrarrecibo');
        else if (!/^\d+$/.test(f.contrarrecibo)) errs.push('Contrarrecibo solo números');
        if (!f.id_ticket) errs.push('Falta ID Ticket');

        if (!f.nur) errs.push('Falta NUR');
        else if (!/^\d+$/.test(f.nur)) errs.push('NUR solo números');
        else if (!omitida) {
          var exNur = st.nurExistentes[f.nur];
          if (exNur && exNur.length) {
            warns.push('Ya existe en sistema: ' + exNur.slice(0, 2).map(function (x) {
              return x.cpt + ' · ' + x.proveedor + ' (' + isoADMY(x.fecha_solicitud) + ')';
            }).join(' / ') + (exNur.length > 2 ? ' (+' + (exNur.length - 2) + ')' : ''));
          }
          var filasMismo = (nursArchivoFilas[f.nur] || []).filter(function (n) { return n !== f.filaExcel; });
          if (filasMismo.length) warns.push('Repetido en archivo (fila' + (filasMismo.length > 1 ? 's ' : ' ') + filasMismo.join(', ') + ')');
        }

        if (!f.cpt) errs.push('Falta CPT');
        if (!desc) errs.push('Falta descripción');

        var fechaSol = f.fecha_solicitud ? f.fecha_solicitud : hoy;
        if (fechaSol === 'invalid') errs.push('Fecha solicitud inválida (usa dd/mm/aaaa)');
        else if (fechaSol > hoy) errs.push('Fecha solicitud futura');

        if (f.fecha_carga === 'invalid') errs.push('Fecha de carga inválida (usa dd/mm/aaaa)');
        else if (f.fecha_carga && f.fecha_carga > hoy) errs.push('Fecha de carga futura');
        else if (f.fecha_carga && fechaSol !== 'invalid' && f.fecha_carga < fechaSol) {
          errs.push('Fecha de carga anterior a solicitud');
        }

        var est = f.fecha_carga ? ESTATUS.CARG : (f.estatus === norm(ESTATUS.ACL) ? ESTATUS.ACL : ESTATUS.PEND);
        return {
          filaExcel: f.filaExcel,
          omitida: omitida,
          cptNota: cptNota,
          cliente: cRes.nombre, proveedor: pRes.nombre, solicitante: solNombre,
          tipo_servicio: tRes.nombre, descripcion: desc,
          datos: {
            anio_surtido: anio,
            mes_surtido: (esFarm && f.mes && f.mes !== 'invalid') ? f.mes : null,
            cliente_id: cRes.id,
            proveedor_id: pRes.id,
            solicitante_id: null,
            tipo_servicio_id: tRes.id,
            contrarrecibo: f.contrarrecibo,
            nur: f.nur,
            cpt: f.cpt,
            descripcion: desc,
            fecha_solicitud: fechaSol,
            fecha_carga: f.fecha_carga || null,
            estatus: est,
            id_ticket: f.id_ticket || null,
            notas: f.notas || null
          },
          errs: errs,
          warns: warns
        };
      });

      var totalNuevosCat = Object.keys(nuevosCat.clientes).length + Object.keys(nuevosCat.proveedores).length +
        Object.keys(nuevosCat.solicitantes).length + Object.keys(nuevosCat.tipos_servicio).length;
      var activas = st.evaluadas.filter(function (x) { return !x.omitida; });
      var omitidasCount = st.evaluadas.length - activas.length;
      var validas = activas.filter(function (x) { return !x.errs.length; });
      var conError = activas.filter(function (x) { return x.errs.length; });
      var conWarn = validas.filter(function (x) { return x.warns.length; });

      var html =
        '<div class="masivo-stats">' +
          '<b>' + esc(st.nombreArchivo) + '</b>' +
          '<span class="badge neutral">' + st.evaluadas.length + ' filas leídas</span>' +
          '<span class="badge ok">' + validas.length + ' válidas</span>' +
          (conWarn.length ? '<span class="badge warn">' + conWarn.length + ' con NUR repetido</span>' : '') +
          (conError.length ? '<span class="badge bad">' + conError.length + ' con errores</span>' : '') +
          (omitidasCount ? '<span class="badge neutral">' + omitidasCount + ' omitidas</span>' : '') +
          '<span class="spacer"></span>' +
          '<button type="button" class="btn-ghost btn-sm" id="masivo-limpiar">Quitar archivo</button>' +
          '<button type="button" class="btn-primary btn-sm" id="masivo-importar"' + (validas.length ? '' : ' disabled') + '>' + icon('i-check') + 'Validado y cargar ' + validas.length + (validas.length === 1 ? ' registro' : ' registros') + '</button>' +
        '</div>';

      if (cptMultiList.length) {
        var cptPend = cptMultiList.filter(function (x) { return x.elegidaIdx == null; }).length;
        html += '<div class="homolog-box mt-12">' +
          '<div class="row"><b>Selección de CPT (múltiples opciones en catálogo)</b>' +
            (cptPend ? '<span class="badge warn">' + cptPend + ' por elegir</span>' : '<span class="badge ok">Todos elegidos</span>') +
          '</div>' +
          '<p class="card-hint mt-8">Estos CPT tienen más de una descripción en el catálogo de procedimientos. Elige la correcta para cada fila:</p>' +
          '<div class="homolog-list">' +
          cptMultiList.map(function (c) {
            return '<div class="homolog-item">' +
              '<div class="homolog-meta"><div class="row"><span class="badge neutral plain">Fila ' + c.filaExcel + '</span><b class="mono">CPT ' + esc(c.cpt) + '</b></div></div>' +
              '<div class="homolog-ctrl">' +
                c.opciones.map(function (o, oi) {
                  var act = c.elegidaIdx === oi;
                  return '<button type="button" class="' + (act ? 'btn-primary' : 'btn-ghost') + ' btn-sm" data-cpt-fila="' + c.filaExcel + '" data-cpt-idx="' + oi + '">' +
                    (act ? icon('i-check') : '') + esc(limpiar(o.descripcion).toUpperCase()) + ' · ' + esc(o.tipo_servicio) + '</button>';
                }).join('') +
              '</div>' +
            '</div>';
          }).join('') +
          '</div></div>';
      }

      if (homologList.length) {
        var sinResolver = homologList.filter(function (h) { return !st.mapeoCat[h.catKey][h.keyNorm]; }).length;
        html += '<div class="homolog-box mt-12">' +
          '<div class="row"><b>Homologación de catálogos</b>' +
            (sinResolver
              ? '<span class="badge warn">' + sinResolver + (sinResolver === 1 ? ' valor pendiente' : ' valores pendientes') + '</span>'
              : '<span class="badge ok">Todos resueltos</span>') +
          '</div>' +
          '<p class="card-hint mt-8">Algunos valores del Excel no coinciden exactamente con los catálogos registrados. Elige el registro correcto para evitar duplicados o dalo de alta como nuevo.</p>' +
          '<div class="homolog-list">' +
          homologList.map(function (h) {
            var selVal = st.mapeoCat[h.catKey][h.keyNorm] || '';
            var simIds = {};
            h.similares.forEach(function (s) { simIds[s.id] = true; });
            var activos = state.cat[h.catKey].filter(function (x) { return x.activo; });
            var otros = activos.filter(function (x) { return !simIds[x.id]; });

            var msg = h.similares.length
              ? 'No se encontró <b>' + esc(h.nombreVal) + '</b>, pero tenemos ' + (h.similares.length === 1 ? 'este similar registrado' : 'estos similares registrados') + '. ¿Alguno es el correcto?'
              : (h.inactivo
                ? '<b>' + esc(h.nombreVal) + '</b> está desactivado en el catálogo. Puedes elegir otro o reactivarlo/darlo de alta.'
                : 'No se encontró <b>' + esc(h.nombreVal) + '</b> ni hay similares registrados.');

            var btnsSim = h.similares.slice(0, 3).map(function (s) {
              var activo = String(selVal) === String(s.id);
              return '<button type="button" class="' + (activo ? 'btn-primary' : 'btn-ghost') + ' btn-sm" data-h-pick="' + s.id + '" data-h-cat="' + h.catKey + '" data-h-key="' + esc(h.keyNorm) + '">' +
                (activo ? icon('i-check') : '') + 'Usar: ' + esc(s.nombre) + '</button>';
            }).join('');

            var opts = '<option value="">-- Elige una opción --</option>';
            if (h.similares.length) {
              opts += '<optgroup label="Similares encontrados">' + h.similares.map(function (s) {
                return '<option value="' + s.id + '"' + (String(selVal) === String(s.id) ? ' selected' : '') + '>' + esc(s.nombre) + '</option>';
              }).join('') + '</optgroup>';
            }
            if (otros.length) {
              opts += '<optgroup label="Todos en el catálogo">' + otros.map(function (s) {
                return '<option value="' + s.id + '"' + (String(selVal) === String(s.id) ? ' selected' : '') + '>' + esc(s.nombre) + '</option>';
              }).join('') + '</optgroup>';
            }
            opts += '<option value="__NEW__"' + (selVal === '__NEW__' ? ' selected' : '') + '>+ ' + (h.inactivo ? 'Reactivar' : 'Dar de alta como nuevo') + ' ("' + esc(h.nombreVal) + '")</option>';

            return '<div class="homolog-item">' +
              '<div class="homolog-meta">' +
                '<div class="row"><span class="badge neutral plain">' + esc(h.etiqueta) + '</span><b>' + esc(h.nombreVal) + '</b><span class="muted" style="font-size:12px">(' + h.count + (h.count === 1 ? ' fila' : ' filas') + ')</span></div>' +
                '<span class="card-hint">' + msg + '</span>' +
              '</div>' +
              '<div class="homolog-ctrl">' + btnsSim +
                '<select class="field" data-h-sel="1" data-h-cat="' + h.catKey + '" data-h-key="' + esc(h.keyNorm) + '">' + opts + '</select>' +
              '</div>' +
            '</div>';
          }).join('') +
          '</div></div>';
      }

      if (totalNuevosCat) {
        var resumenCat = [
          Object.keys(nuevosCat.clientes).length && (Object.keys(nuevosCat.clientes).length + ' cliente(s)'),
          Object.keys(nuevosCat.proveedores).length && (Object.keys(nuevosCat.proveedores).length + ' proveedor(es)'),
          Object.keys(nuevosCat.solicitantes).length && (Object.keys(nuevosCat.solicitantes).length + ' solicitante(s)'),
          Object.keys(nuevosCat.tipos_servicio).length && (Object.keys(nuevosCat.tipos_servicio).length + ' tipo(s) de servicio')
        ].filter(Boolean).join(', ');
        html += '<div class="notice info mt-12">' + icon('i-info') + '<span>Al importar se darán de alta o reactivarán: <b>' + esc(resumenCat) + '</b>.</span></div>';
      }
      if (conError.length && validas.length) {
        html += '<div class="notice warn mt-12">' + icon('i-alert') + '<span>Las <b>' + conError.length + '</b> filas con errores se omitirán; solo se importarán las <b>' + validas.length + '</b> válidas.</span></div>';
      } else if (conError.length && !validas.length) {
        html += '<div class="notice bad mt-12">' + icon('i-alert') + '<span>Todas las filas tienen errores pendientes. Revisa los paneles de arriba o la columna <b>Detalle / Acción</b> en la tabla para habilitar el botón <b>Importar</b>.</span></div>';
      }

      var visibles = st.evaluadas.filter(function (r) {
        if (st.filtroPrev === 'errores') return !r.omitida && r.errs.length;
        if (st.filtroPrev === 'nurs') return !r.omitida && !r.errs.length && r.warns.length;
        return true;
      });
      var faltaTag = '<span class="badge bad plain">Falta</span>';

      html += '<div class="toolbar mt-12">' +
        '<div class="seg" role="group" aria-label="Filtrar vista previa">' +
          '<button type="button" class="seg-btn" data-prev-filtro="todas" aria-selected="' + (st.filtroPrev === 'todas') + '">Todas (' + st.evaluadas.length + ')</button>' +
          '<button type="button" class="seg-btn" data-prev-filtro="errores" aria-selected="' + (st.filtroPrev === 'errores') + '">Con errores (' + conError.length + ')</button>' +
          '<button type="button" class="seg-btn" data-prev-filtro="nurs" aria-selected="' + (st.filtroPrev === 'nurs') + '">NUR duplicados (' + conWarn.length + ')</button>' +
        '</div>' +
      '</div>';

      html += '<div class="table-wrap mt-12" style="max-height:420px;overflow:auto"><table class="grid"><thead><tr>' +
        '<th>Fila</th><th>Estado</th><th>Año</th><th>Mes</th><th>Cliente</th><th>Proveedor</th><th>Contrarrecibo</th><th>ID Ticket</th><th>NUR</th><th>CPT</th><th>Descripción</th><th>Tipo</th><th>Solicitante</th><th>F. Solicitud</th><th>F. Carga</th><th>Detalle / Acción</th>' +
        '</tr></thead><tbody>' +
        (visibles.length ? visibles.map(function (r) {
          var cls = r.omitida ? '' : (r.errs.length ? 'row-bad' : (r.warns.length ? 'row-warn' : ''));
          var estBadge = r.omitida
            ? '<span class="badge neutral">Omitida</span>'
            : (r.errs.length ? '<span class="badge bad">Error</span>' : (r.warns.length ? '<span class="badge warn">NUR repetido</span>' : '<span class="badge ok">Válida</span>'));
          var btnVerNur = (!r.omitida && st.nurExistentes[r.datos.nur] && st.nurExistentes[r.datos.nur].length)
            ? '<button type="button" class="btn-ghost btn-sm" style="margin-top:4px;margin-right:4px" data-ver-nur="' + esc(r.datos.nur) + '">Ver información</button>'
            : '';
          var btnOmitir = (r.warns.length || r.omitida)
            ? '<button type="button" class="btn-ghost btn-sm" style="margin-top:4px" data-omitir-fila="' + r.filaExcel + '">' + (r.omitida ? 'Incluir fila' : 'Omitir fila') + '</button>'
            : '';
          var det = r.omitida
            ? '<span class="muted">Se omitirá en la carga</span>' + btnOmitir
            : (r.errs.length
              ? '<ul class="masivo-err-list">' + r.errs.map(function (e) { return '<li>' + esc(e) + '</li>'; }).join('') + '</ul>' + btnVerNur
              : (r.warns.length
                ? '<div style="color:var(--warn-ink);font-size:12px">' + esc(r.warns.join(' · ')) + '</div>' + (r.cptNota ? '<div class="muted" style="font-size:11.5px">' + esc(r.cptNota) + '</div>' : '') + btnVerNur + btnOmitir
                : '<span class="muted">' + esc(r.cptNota || 'Lista') + '</span>'));
          return '<tr class="' + cls + '"' + (r.omitida ? ' style="opacity:.55"' : '') + '>' +
            '<td class="num">' + r.filaExcel + '</td><td>' + estBadge + '</td>' +
            '<td class="num">' + (r.datos.anio_surtido ? esc(r.datos.anio_surtido) : faltaTag) + '</td>' +
            '<td class="num">' + (r.datos.mes_surtido ? esc(nombreMes(r.datos.mes_surtido)) : '—') + '</td>' +
            '<td>' + (r.cliente ? esc(r.cliente) : faltaTag) + '</td><td>' + (r.proveedor ? esc(r.proveedor) : faltaTag) + '</td>' +
            '<td class="mono">' + (r.datos.contrarrecibo ? esc(r.datos.contrarrecibo) : faltaTag) + '</td>' +
            '<td class="mono">' + (r.datos.id_ticket ? esc(r.datos.id_ticket) : faltaTag) + '</td>' +
            '<td class="mono">' + (r.datos.nur ? esc(r.datos.nur) : faltaTag) + '</td>' +
            '<td class="mono">' + (r.datos.cpt ? esc(r.datos.cpt) : faltaTag) + '</td>' +
            '<td>' + (r.descripcion ? esc(r.descripcion) : faltaTag) + '</td>' +
            '<td>' + (r.tipo_servicio ? esc(r.tipo_servicio) : faltaTag) + '</td><td>' + esc(r.solicitante) + '</td>' +
            '<td class="num">' + (!r.datos.fecha_solicitud ? faltaTag : (r.datos.fecha_solicitud === 'invalid' ? '<span class="badge bad plain">Inválida</span>' : isoADMY(r.datos.fecha_solicitud))) + '</td>' +
            '<td class="num">' + (r.datos.fecha_carga === 'invalid' ? '<span class="badge bad plain">Inválida</span>' : (r.datos.fecha_carga ? isoADMY(r.datos.fecha_carga) : '—')) + '</td>' +
            '<td>' + det + '</td></tr>';
        }).join('') : '<tr><td colspan="16" class="empty">No hay filas en este filtro.</td></tr>') +
        '</tbody></table></div>';

      var oldPrevWrap = $('.table-wrap', prev);
      var prevTop = oldPrevWrap ? oldPrevWrap.scrollTop : 0;
      var prevLeft = oldPrevWrap ? oldPrevWrap.scrollLeft : 0;
      prev.innerHTML = html;
      var newPrevWrap = $('.table-wrap', prev);
      if (newPrevWrap) { newPrevWrap.scrollTop = prevTop; newPrevWrap.scrollLeft = prevLeft; }
      $$('[data-prev-filtro]', prev).forEach(function (b) {
        b.addEventListener('click', function () { st.filtroPrev = b.dataset.prevFiltro; evaluarYMostrar(); });
      });
      $$('[data-cpt-fila]', prev).forEach(function (b) {
        b.addEventListener('click', function () {
          st.cptEleccion[b.dataset.cptFila] = +b.dataset.cptIdx;
          evaluarYMostrar();
        });
      });
      $$('[data-ver-nur]', prev).forEach(function (b) {
        b.addEventListener('click', function () { verInfoNur(b.dataset.verNur); });
      });
      $$('[data-omitir-fila]', prev).forEach(function (b) {
        b.addEventListener('click', function () {
          var fNum = b.dataset.omitirFila;
          if (st.omitidas[fNum]) delete st.omitidas[fNum]; else st.omitidas[fNum] = true;
          evaluarYMostrar();
        });
      });
      $$('[data-h-pick]', prev).forEach(function (b) {
        b.addEventListener('click', function () {
          st.mapeoCat[b.dataset.hCat][b.dataset.hKey] = b.dataset.hPick;
          evaluarYMostrar();
        });
      });
      $$('[data-h-sel]', prev).forEach(function (sel) {
        sel.addEventListener('change', function () {
          if (sel.value) st.mapeoCat[sel.dataset.hCat][sel.dataset.hKey] = sel.value;
          else delete st.mapeoCat[sel.dataset.hCat][sel.dataset.hKey];
          evaluarYMostrar();
        });
      });
      $('#masivo-limpiar', prev).addEventListener('click', function () { st.crudas = []; st.evaluadas = []; prev.hidden = true; prev.innerHTML = ''; });
      $('#masivo-importar', prev).addEventListener('click', function () { importarFilasMasivas(validas, conWarn, nuevosCat); });
    }

    async function importarFilasMasivas(validas, conWarn, nuevosCat) {
      if (!validas.length || st.importando) return;
      var listaNuevos = [];
      ['clientes', 'proveedores', 'tipos_servicio'].forEach(function (ck) {
        Object.keys(nuevosCat[ck]).forEach(function (kn) {
          var nom = nuevosCat[ck][kn];
          var sim = similaresCatalogo(ck, nom);
          listaNuevos.push({ cat: ck, nombre: nom, sim: sim });
        });
      });
      if (listaNuevos.length) {
        var okCat = await confirmar(
          '¿Autorizar alta de ' + listaNuevos.length + (listaNuevos.length === 1 ? ' valor nuevo' : ' valores nuevos') + ' en catálogos?',
          '<p class="card-hint" style="margin-bottom:8px">Se crearán o reactivarán estos registros antes de cargar los agregados:</p>' +
          '<ul style="margin:0;padding-left:18px;font-size:12.5px">' +
            listaNuevos.map(function (x) {
              return '<li><b>' + esc(x.nombre) + '</b> (' + esc(x.cat) + ')' + (x.sim.length ? ' <span style="color:var(--warn-ink)">— similar a: ' + esc(x.sim[0].nombre) + '</span>' : '') + '</li>';
            }).join('') +
          '</ul>',
          'Autorizar y continuar'
        );
        if (!okCat) return;
      }
      if (conWarn.length) {
        var detalleDup = conWarn.slice(0, 6).map(function (r) {
          return '<li><b>Fila ' + r.filaExcel + ' · NUR ' + esc(r.datos.nur) + ':</b> ' + esc(r.warns.join(' · ')) + '</li>';
        }).join('') + (conWarn.length > 6 ? '<li>…y ' + (conWarn.length - 6) + ' más.</li>' : '');
        var ok = await confirmar(
          'Hay ' + conWarn.length + (conWarn.length === 1 ? ' fila' : ' filas') + ' con NUR repetido',
          '<p class="card-hint" style="margin-bottom:8px">¿Es otro estudio del mismo paciente? Si prefieres no subir alguno, cancela y haz clic en <b>Omitir fila</b> en la vista previa.</p>' +
          '<ul style="margin:0;padding-left:18px;font-size:12.5px">' + detalleDup + '</ul>',
          'Importar de todas formas'
        );
        if (!ok) return;
      }

      st.importando = true;
      var btn = $('#masivo-importar', prev);
      cargando(btn, true, 'Importando…');
      try {
        // 1. Obtener/crear solicitante del usuario en sesión y dar de alta catálogos nuevos elegidos
        var solIdUsuario = await obtenerSolicitanteUsuarioId();
        var cats = ['clientes', 'proveedores', 'tipos_servicio'];
        for (var ci = 0; ci < cats.length; ci++) {
          var ck = cats[ci], keys = Object.keys(nuevosCat[ck]);
          for (var ki = 0; ki < keys.length; ki++) {
            await altaCatalogo(ck, nuevosCat[ck][keys[ki]]);
          }
        }
        validas.forEach(function (r) {
          r.datos.solicitante_id = solIdUsuario;
          var mapa = { cliente_id: 'clientes', proveedor_id: 'proveedores', tipo_servicio_id: 'tipos_servicio' };
          Object.keys(mapa).forEach(function (campoId) {
            var val = r.datos[campoId];
            if (typeof val === 'string' && val.indexOf('__NEW__:') === 0) {
              var item = buscarEnCatalogo(mapa[campoId], val.slice(8));
              if (!item) throw new Error('No se encontró el ID creado para ' + val.slice(8));
              r.datos[campoId] = item.id;
            }
          });
        });

        // 2. Insertar en lotes de 100
        var insertados = 0;
        var loteSize = 100;
        for (var i = 0; i < validas.length; i += loteSize) {
          var lote = validas.slice(i, i + loteSize);
          var payload = lote.map(function (r) { return r.datos; });
          var res = await sb.from('agregados').insert(payload).select('id');
          if (res.error) throw res.error;
          insertados += lote.length;
          lote.forEach(function (r) {
            capturados.push({
              id_ticket: r.datos.id_ticket,
              contrarrecibo: r.datos.contrarrecibo,
              nur: r.datos.nur,
              cpt: r.datos.cpt,
              descripcion: r.datos.descripcion,
              tipo_servicio: nombreDe('tipos_servicio', r.datos.tipo_servicio_id)
            });
          });
        }

        state.consultaSucia = true;
        actualizarContadorNav();
        var hayNuevoAnio = validas.some(function (r) { return state.anios.indexOf(r.datos.anio_surtido) < 0; });
        if (hayNuevoAnio) await cargarCatalogos();
        pintarSesion();
        toast('ok', 'Carga masiva completada', insertados + (insertados === 1 ? ' agregado guardado' : ' agregados guardados'));
        st.crudas = []; st.evaluadas = [];
        prev.innerHTML = '<div class="notice ok">' + icon('i-check') + '<span><b>Listo.</b> Se importaron <b>' + insertados + '</b> ' + (insertados === 1 ? 'registro' : 'registros') + ' correctamente. Puedes subir otro archivo o ir a <a href="#consulta" style="text-decoration:underline;font-weight:700">Consulta</a>.</span></div>';
      } catch (e) {
        toast('bad', 'Error en la carga masiva', mensajeError(e));
        cargando(btn, false);
      } finally {
        st.importando = false;
      }
    }
  }

  /* ---------- Capturados en esta sesión (para copiarlos juntos al correo) ---------- */
  var capturados = [];
  // Pantalla Nuevo agregado más la lista "Capturados en esta sesión".
  function iniciarNuevo() {
    var panel = document.createElement('div');
    panel.id = 'sesion'; panel.className = 'sesion'; panel.hidden = true;
    $('#form-nuevo').parentNode.appendChild(panel);
    panel.addEventListener('click', function (e) {
      if (e.target.closest('[data-copiar-sesion]')) copiarParaCorreo(capturados);
      if (e.target.closest('[data-vaciar-sesion]')) { capturados = []; pintarSesion(); }
    });
    var hintUno = state.catalogoCPT
      ? 'Todos los campos con <span style="color:var(--bad)">*</span> son obligatorios. El <b>tipo de servicio</b> y la <b>descripción</b> se llenan solos con el CPT. Al guardar se conservan cliente, proveedor, solicitante, contrarrecibo y fecha para capturar el siguiente estudio más rápido.'
      : 'Todos los campos con <span style="color:var(--bad)">*</span> son obligatorios. Al guardar se conservan cliente, proveedor, solicitante, tipo, contrarrecibo y fecha para capturar el siguiente estudio más rápido.';
    var hintMasivo = 'Sube un archivo Excel (.xlsx, .xls o .csv) con múltiples agregados para validarlos e importarlos todos juntos.';
    var hintEl = $('#nuevo-hint');
    if (hintEl) hintEl.innerHTML = hintUno;

    Formulario($('#form-nuevo'), { modo: 'nuevo', onCreado: function (r) { capturados.push(r); pintarSesion(); } });
    iniciarMasivo();

    $$('[data-nuevo-modo]', $('#view-nuevo')).forEach(function (btn) {
      btn.addEventListener('click', function () {
        var modo = btn.dataset.nuevoModo;
        $$('[data-nuevo-modo]', $('#view-nuevo')).forEach(function (b) { b.setAttribute('aria-selected', b === btn ? 'true' : 'false'); });
        $('#form-nuevo').hidden = modo !== 'uno';
        $('#masivo-wrap').hidden = modo !== 'masivo';
        if (hintEl) hintEl.innerHTML = modo === 'masivo' ? hintMasivo : hintUno;
      });
    });
  }
  // Dibujo la lista de lo capturado en esta sesión con su botón de copiar.
  function pintarSesion() {
    var panel = $('#sesion'); if (!panel) return;
    panel.hidden = !capturados.length;
    if (!capturados.length) { panel.innerHTML = ''; return; }
    panel.innerHTML = '<div class="sesion-head"><b>Capturados en esta sesión: ' + capturados.length + '</b><span class="spacer"></span>' +
      '<button type="button" class="btn-primary btn-sm" data-copiar-sesion>' + icon('i-copy') + 'Copiar tabla para correo</button>' +
      '<button type="button" class="btn-ghost btn-sm" data-vaciar-sesion>Vaciar lista</button></div>' +
      '<div style="overflow-x:auto"><table><tr>' + COPIA_ENC.map(function (h) { return '<th>' + h + '</th>'; }).join('') + '</tr>' +
      capturados.map(function (r) { return '<tr>' + copiaValores(r).map(function (v) { return '<td>' + esc(v) + '</td>'; }).join('') + '</tr>'; }).join('') +
      '</table></div><p class="card-hint mt-8">La lista se vacía al cerrar o recargar la página. Lo guardado ya está en la base.</p>';
  }

  /* ---------- Actualizar agregado masivamente (estatus / fecha de carga / notas) ---------- */
  function descargarPlantillaActualizar() {
    if (!window.XLSX) { toast('bad', 'No se cargó la librería de Excel'); return; }
    var enc = ['NUR', 'CPT', 'FECHA DE CARGA', 'ESTATUS', 'NOTAS'];
    var ejemplo = [
      { t: 's', v: '987654321' },
      { t: 's', v: '70450' },
      { t: 's', v: isoADMY(hoyISO()) },
      { t: 's', v: 'CARGADO' },
      { t: 's', v: '' }
    ];
    var wb = XLSX.utils.book_new();
    var ws = XLSX.utils.aoa_to_sheet([enc]);
    ejemplo.forEach(function (c, i) { ws[XLSX.utils.encode_cell({ r: 1, c: i })] = c; });
    ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: 1, c: enc.length - 1 } });
    ws['!cols'] = [18, 16, 18, 32, 34].map(function (w) { return { wch: w }; });
    XLSX.utils.book_append_sheet(wb, ws, 'ACTUALIZAR');

    var inst = [
      ['INSTRUCCIONES PARA ACTUALIZACIÓN MASIVA'],
      ['1. Este apartado solo actualiza registros que YA existen en la base (no crea altas nuevas).'],
      ['2. NUR es obligatorio. CPT es recomendado para identificar el estudio cuando un mismo NUR tiene varios agregados.'],
      ['3. Si capturas FECHA DE CARGA (dd/mm/aaaa), el estatus pasa automáticamente a CARGADO.'],
      ['4. Si dejas FECHA DE CARGA vacía, puedes cambiar ESTATUS a PENDIENTE o ACLARACIÓN SERVICIO NO BRINDADO.'],
      ['5. NOTAS es opcional: si viene vacía se conserva la nota actual del registro.'],
      ['6. Borra o reemplaza la fila 2 de ejemplo antes de subir tu archivo.']
    ];
    var wsInst = XLSX.utils.aoa_to_sheet(inst);
    wsInst['!cols'] = [{ wch: 110 }];
    XLSX.utils.book_append_sheet(wb, wsInst, 'INSTRUCCIONES');
    XLSX.writeFile(wb, 'plantilla_actualizar_agregados.xlsx');
  }

  function iniciarActualizar() {
    var wrap = $('#actualizar-wrap');
    if (!wrap) return;
    wrap.innerHTML =
      '<div class="toolbar" style="margin-bottom:14px">' +
        '<button type="button" class="btn-ghost btn-sm" id="act-tpl">' + icon('i-download') + 'Descargar plantilla Excel</button>' +
        '<span class="card-hint">Columnas: <b>NUR</b>, <b>CPT</b> (opcional si es único), <b>FECHA DE CARGA</b>, <b>ESTATUS</b> y <b>NOTAS</b>.</span>' +
      '</div>' +
      '<div class="dropzone" id="act-drop" tabindex="0" role="button" aria-label="Seleccionar archivo Excel para actualizar">' +
        icon('i-upload') +
        '<b>Haz clic o arrastra aquí tu archivo Excel (.xlsx, .xls, .csv)</b>' +
        '<span>Se buscarán los registros existentes y verás una vista previa antes de aplicar los cambios.</span>' +
        '<input type="file" id="act-file" accept=".xlsx,.xls,.csv" hidden />' +
      '</div>' +
      '<div id="act-preview" class="mt-16" hidden></div>';

    var st = { nombreArchivo: '', crudas: [], evaluadas: [], dbByNur: {}, elegidos: {}, filtro: 'todas', guardando: false };
    var inp = $('#act-file', wrap), drop = $('#act-drop', wrap), prev = $('#act-preview', wrap);

    $('#act-tpl', wrap).addEventListener('click', descargarPlantillaActualizar);
    drop.addEventListener('click', function () { if (!st.guardando) inp.click(); });
    drop.addEventListener('keydown', function (e) { if ((e.key === 'Enter' || e.key === ' ') && !st.guardando) { e.preventDefault(); inp.click(); } });
    drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('is-drag'); });
    drop.addEventListener('dragleave', function () { drop.classList.remove('is-drag'); });
    drop.addEventListener('drop', function (e) {
      e.preventDefault(); drop.classList.remove('is-drag');
      if (!st.guardando && e.dataTransfer.files && e.dataTransfer.files[0]) leerArchivoAct(e.dataTransfer.files[0]);
    });
    inp.addEventListener('change', function () {
      if (inp.files && inp.files[0]) leerArchivoAct(inp.files[0]);
      inp.value = '';
    });

    async function leerArchivoAct(file) {
      if (!window.XLSX) { toast('bad', 'No se cargó la librería de Excel'); return; }
      st.nombreArchivo = file.name;
      prev.hidden = false;
      prev.innerHTML = '<div class="notice info"><span class="spinner" style="width:14px;height:14px"></span><span>Buscando registros en la base para <b>' + esc(file.name) + '</b>…</span></div>';
      try {
        var buf = await file.arrayBuffer();
        var wb = XLSX.read(buf, { type: 'array', cellDates: false });
        var hojaNombre = wb.SheetNames.filter(function (n) { return norm(n) === 'ACTUALIZAR'; })[0] || wb.SheetNames[0];
        var ws = wb.Sheets[hojaNombre];
        if (!ws || !ws['!ref']) throw new Error('La hoja está vacía.');
        var rng = XLSX.utils.decode_range(ws['!ref']);
        var cols = {};
        for (var c = rng.s.c; c <= rng.e.c; c++) {
          var hCell = ws[XLSX.utils.encode_cell({ r: rng.s.r, c: c })];
          var hKey = MASIVO_MAP[norm(celdaTextoExcel(hCell))];
          if (hKey && cols[hKey] == null) cols[hKey] = c;
        }
        if (cols.nur == null) throw new Error('Falta la columna obligatoria NUR en la fila 1.');
        if (cols.fecha_carga == null && cols.estatus == null && cols.notas == null) {
          throw new Error('El archivo debe incluir al menos una columna por actualizar: FECHA DE CARGA, ESTATUS o NOTAS.');
        }

        var filas = [];
        for (var r = rng.s.r + 1; r <= rng.e.r; r++) {
          var celda = function (k) { return cols[k] == null ? null : ws[XLSX.utils.encode_cell({ r: r, c: cols[k] })]; };
          var raw = {
            filaExcel: r + 1,
            nur: celdaTextoExcel(celda('nur')),
            cpt: celdaTextoExcel(celda('cpt')).toUpperCase(),
            fecha_carga: celdaFechaExcel(celda('fecha_carga')),
            estatus: norm(celdaTextoExcel(celda('estatus'))),
            id_ticket: celdaTextoExcel(celda('id_ticket')).toUpperCase(),
            notas: celdaTextoExcel(celda('notas'))
          };
          var vacia = !raw.nur && !raw.cpt && !raw.fecha_carga && !raw.estatus && !raw.notas;
          if (!vacia) filas.push(raw);
        }
        if (!filas.length) throw new Error('No se encontraron filas con datos debajo de los encabezados.');

        st.crudas = filas;
        st.dbByNur = {};
        st.elegidos = {};
        st.filtro = 'todas';

        var nurs = Array.from(new Set(filas.map(function (f) { return f.nur; }).filter(function (n) { return /^\d+$/.test(n); })));
        for (var i = 0; i < nurs.length; i += 100) {
          var chunk = nurs.slice(i, i + 100);
          var res = await sb.from('v_agregados')
            .select('id,nur,cpt,descripcion,cliente,proveedor,fecha_solicitud,fecha_carga,estatus,notas')
            .in('nur', chunk).eq('eliminado', false)
            .order('fecha_solicitud', { ascending: false }).order('id', { ascending: false });
          if (res.error) throw res.error;
          (res.data || []).forEach(function (x) {
            if (!st.dbByNur[x.nur]) st.dbByNur[x.nur] = [];
            st.dbByNur[x.nur].push(x);
          });
        }
        evaluarYMostrarAct();
      } catch (e) {
        prev.innerHTML = '<div class="notice bad">' + icon('i-alert') + '<span><b>No se pudo leer el archivo.</b> ' + esc(e.message || e) + '</span></div>';
      }
    }

    function evaluarYMostrarAct() {
      var hoy = hoyISO();
      var ambiguos = [];
      st.evaluadas = st.crudas.map(function (f) {
        var errs = [];
        var candidatos = [];
        var target = null;

        if (!f.nur) errs.push('Falta NUR');
        else if (!/^\d+$/.test(f.nur)) errs.push('NUR solo números');
        else {
          var lista = st.dbByNur[f.nur] || [];
          if (!lista.length) {
            errs.push('NUR no encontrado en la base');
          } else {
            var filtrados = f.cpt ? lista.filter(function (x) { return norm(x.cpt) === norm(f.cpt); }) : lista;
            if (f.cpt && !filtrados.length) {
              errs.push('No existe estudio con CPT ' + f.cpt + ' para este NUR');
            } else if (filtrados.length === 1) {
              target = filtrados[0];
            } else {
              candidatos = filtrados;
              var elId = st.elegidos[f.filaExcel];
              target = filtrados.filter(function (x) { return x.id === elId; })[0] || null;
              ambiguos.push({ filaExcel: f.filaExcel, nur: f.nur, candidatos: candidatos, elegidoId: target ? target.id : null });
              if (!target) errs.push('Hay ' + filtrados.length + ' registros con este NUR: elige cuál actualizar arriba');
            }
          }
        }

        if (!f.fecha_carga && !f.estatus && !f.notas) {
          errs.push('Indica fecha de carga, estatus o notas a actualizar');
        }

        var nuevaFc = f.fecha_carga;
        if (nuevaFc === 'invalid') errs.push('Fecha de carga inválida (usa dd/mm/aaaa)');
        else if (nuevaFc && nuevaFc > hoy) errs.push('Fecha de carga futura');
        else if (nuevaFc && target && target.fecha_solicitud && nuevaFc < target.fecha_solicitud) {
          errs.push('Fecha de carga anterior a solicitud (' + isoADMY(target.fecha_solicitud) + ')');
        }

        var nuevoEst = null;
        if (nuevaFc && nuevaFc !== 'invalid') {
          nuevoEst = ESTATUS.CARG;
        } else if (f.estatus) {
          if (f.estatus === norm(ESTATUS.PEND)) { nuevoEst = ESTATUS.PEND; nuevaFc = null; }
          else if (f.estatus === norm(ESTATUS.ACL)) { nuevoEst = ESTATUS.ACL; nuevaFc = null; }
          else if (f.estatus === norm(ESTATUS.CARG)) {
            if (target && target.fecha_carga) { nuevoEst = ESTATUS.CARG; nuevaFc = target.fecha_carga; }
            else errs.push('Para marcar CARGADO captura la fecha de carga');
          } else {
            errs.push('Estatus inválido (usa PENDIENTE, ACLARACIÓN SERVICIO NO BRINDADO o fecha de carga)');
          }
        } else if (target) {
          nuevoEst = target.estatus;
          nuevaFc = target.fecha_carga || null;
        }

        var payload = null;
        if (target && !errs.length) {
          payload = {
            fecha_carga: nuevaFc || null,
            estatus: nuevoEst
          };
          if (f.notas) payload.notas = f.notas;
        }

        return {
          filaExcel: f.filaExcel,
          nur: f.nur,
          cpt: f.cpt,
          target: target,
          payload: payload,
          notasNuevas: f.notas,
          errs: errs
        };
      });

      var validas = st.evaluadas.filter(function (x) { return !x.errs.length; });
      var conError = st.evaluadas.filter(function (x) { return x.errs.length; });

      var html =
        '<div class="masivo-stats">' +
          '<b>' + esc(st.nombreArchivo) + '</b>' +
          '<span class="badge neutral">' + st.evaluadas.length + ' filas leídas</span>' +
          '<span class="badge ok">' + validas.length + ' listas para actualizar</span>' +
          (conError.length ? '<span class="badge bad">' + conError.length + ' con errores</span>' : '') +
          '<span class="spacer"></span>' +
          '<button type="button" class="btn-ghost btn-sm" id="act-limpiar">Quitar archivo</button>' +
          '<button type="button" class="btn-primary btn-sm" id="act-guardar"' + (validas.length ? '' : ' disabled') + '>' + icon('i-check') + 'Validado y actualizar ' + validas.length + (validas.length === 1 ? ' registro' : ' registros') + '</button>' +
        '</div>';

      if (ambiguos.length) {
        var pendAmb = ambiguos.filter(function (a) { return !a.elegidoId; }).length;
        html += '<div class="homolog-box mt-12">' +
          '<div class="row"><b>NUR con varios estudios registrados</b>' +
            (pendAmb ? '<span class="badge warn">' + pendAmb + ' por elegir</span>' : '<span class="badge ok">Todos elegidos</span>') +
          '</div>' +
          '<p class="card-hint mt-8">Estos NUR tienen más de un agregado en la base. Elige cuál deseas actualizar (o agrega la columna CPT en tu Excel para hacerlo automático):</p>' +
          '<div class="homolog-list">' +
          ambiguos.map(function (a) {
            return '<div class="homolog-item">' +
              '<div class="homolog-meta"><div class="row"><span class="badge neutral plain">Fila ' + a.filaExcel + '</span><b class="mono">NUR ' + esc(a.nur) + '</b>' +
                '<button type="button" class="btn-ghost btn-sm" data-act-ver="' + esc(a.nur) + '">Ver información</button></div></div>' +
              '<div class="homolog-ctrl">' +
                '<select class="field" data-act-pick="' + a.filaExcel + '">' +
                  '<option value="">-- Elige el estudio a actualizar --</option>' +
                  a.candidatos.map(function (c) {
                    return '<option value="' + c.id + '"' + (a.elegidoId === c.id ? ' selected' : '') + '>' +
                      esc(c.cpt + ' · ' + c.descripcion + ' — ' + c.proveedor + ' (' + isoADMY(c.fecha_solicitud) + ' · ' + c.estatus + ')') +
                    '</option>';
                  }).join('') +
                '</select>' +
              '</div>' +
            '</div>';
          }).join('') +
          '</div></div>';
      }

      if (conError.length && validas.length) {
        html += '<div class="notice warn mt-12">' + icon('i-alert') + '<span>Las <b>' + conError.length + '</b> filas con errores se omitirán; solo se actualizarán las <b>' + validas.length + '</b> listas.</span></div>';
      } else if (conError.length && !validas.length) {
        html += '<div class="notice bad mt-12">' + icon('i-alert') + '<span>Todas las filas tienen errores pendientes. Revisa la columna <b>Detalle / Acción</b> para habilitar el botón de actualizar.</span></div>';
      }

      var visibles = st.evaluadas.filter(function (r) {
        if (st.filtro === 'errores') return r.errs.length;
        return true;
      });

      html += '<div class="toolbar mt-12"><div class="seg" role="group" aria-label="Filtrar vista previa">' +
        '<button type="button" class="seg-btn" data-act-filtro="todas" aria-selected="' + (st.filtro === 'todas') + '">Todas (' + st.evaluadas.length + ')</button>' +
        '<button type="button" class="seg-btn" data-act-filtro="errores" aria-selected="' + (st.filtro === 'errores') + '">Con errores (' + conError.length + ')</button>' +
      '</div></div>';

      html += '<div class="table-wrap mt-12" style="max-height:420px;overflow:auto"><table class="grid"><thead><tr>' +
        '<th>Fila</th><th>Estado</th><th>NUR</th><th>CPT</th><th>Estudio / Proveedor</th><th>Estatus actual → Nuevo</th><th>F. Carga actual → Nueva</th><th>Detalle / Acción</th>' +
        '</tr></thead><tbody>' +
        (visibles.length ? visibles.map(function (r) {
          var cls = r.errs.length ? 'row-bad' : '';
          var estBadge = r.errs.length ? '<span class="badge bad">Error</span>' : '<span class="badge ok">Listo</span>';
          var estudioTxt = r.target
            ? '<div><b>' + esc(r.target.descripcion) + '</b></div><div class="muted" style="font-size:12px">' + esc(r.target.cliente + ' · ' + r.target.proveedor) + '</div>'
            : '<span class="muted">—</span>';
          var estCambio = r.target && r.payload
            ? badgeEstatus(r.target.estatus) + ' → ' + badgeEstatus(r.payload.estatus)
            : (r.target ? badgeEstatus(r.target.estatus) : '—');
          var fcCambio = r.target && r.payload
            ? (r.target.fecha_carga ? isoADMY(r.target.fecha_carga) : '—') + ' → <b>' + (r.payload.fecha_carga ? isoADMY(r.payload.fecha_carga) : '—') + '</b>'
            : (r.target && r.target.fecha_carga ? isoADMY(r.target.fecha_carga) : '—');
          var btnVer = (r.nur && st.dbByNur[r.nur] && st.dbByNur[r.nur].length)
            ? '<button type="button" class="btn-ghost btn-sm" style="margin-top:4px" data-act-ver="' + esc(r.nur) + '">Ver información</button>'
            : '';
          var det = r.errs.length
            ? '<ul class="masivo-err-list">' + r.errs.map(function (e) { return '<li>' + esc(e) + '</li>'; }).join('') + '</ul>' + btnVer
            : '<span class="muted">Se actualizará en Supabase' + (r.notasNuevas ? ' (+ notas)' : '') + '</span>' + (btnVer ? '<br>' + btnVer : '');

          return '<tr class="' + cls + '">' +
            '<td class="num">' + r.filaExcel + '</td><td>' + estBadge + '</td>' +
            '<td class="mono">' + (r.nur ? esc(r.nur) : '<span class="badge bad plain">Falta</span>') + '</td>' +
            '<td class="mono">' + esc((r.target && r.target.cpt) || r.cpt || '—') + '</td>' +
            '<td>' + estudioTxt + '</td>' +
            '<td>' + estCambio + '</td>' +
            '<td class="num">' + fcCambio + '</td>' +
            '<td>' + det + '</td></tr>';
        }).join('') : '<tr><td colspan="8" class="empty">No hay filas en este filtro.</td></tr>') +
        '</tbody></table></div>';

      var oldPrevWrap = $('.table-wrap', prev);
      var prevTop = oldPrevWrap ? oldPrevWrap.scrollTop : 0;
      var prevLeft = oldPrevWrap ? oldPrevWrap.scrollLeft : 0;
      prev.innerHTML = html;
      var newPrevWrap = $('.table-wrap', prev);
      if (newPrevWrap) { newPrevWrap.scrollTop = prevTop; newPrevWrap.scrollLeft = prevLeft; }
      $$('[data-act-filtro]', prev).forEach(function (b) {
        b.addEventListener('click', function () { st.filtro = b.dataset.actFiltro; evaluarYMostrarAct(); });
      });
      $$('[data-act-ver]', prev).forEach(function (b) {
        b.addEventListener('click', function () { verInfoNur(b.dataset.actVer); });
      });
      $$('[data-act-pick]', prev).forEach(function (sel) {
        sel.addEventListener('change', function () {
          if (sel.value) st.elegidos[sel.dataset.actPick] = +sel.value;
          else delete st.elegidos[sel.dataset.actPick];
          evaluarYMostrarAct();
        });
      });
      $('#act-limpiar', prev).addEventListener('click', function () { st.crudas = []; st.evaluadas = []; prev.hidden = true; prev.innerHTML = ''; });
      $('#act-guardar', prev).addEventListener('click', function () { aplicarActualizacionesMasivas(validas); });
    }

    async function aplicarActualizacionesMasivas(validas) {
      if (!validas.length || st.guardando) return;
      st.guardando = true;
      var btn = $('#act-guardar', prev);
      cargando(btn, true, 'Actualizando…');
      try {
        var actualizados = 0;
        for (var i = 0; i < validas.length; i++) {
          var r = validas[i];
          var res = await sb.from('agregados').update(r.payload).eq('id', r.target.id).select('id').single();
          if (res.error) throw res.error;
          actualizados++;
        }
        state.consultaSucia = true;
        actualizarContadorNav();
        toast('ok', 'Actualización completada', actualizados + (actualizados === 1 ? ' agregado actualizado' : ' agregados actualizados'));
        st.crudas = []; st.evaluadas = [];
        prev.innerHTML = '<div class="notice ok">' + icon('i-check') + '<span><b>Listo.</b> Se actualizaron <b>' + actualizados + '</b> ' + (actualizados === 1 ? 'registro' : 'registros') + ' en Supabase. Puedes subir otro archivo o ir a <a href="#consulta" style="text-decoration:underline;font-weight:700">Consulta</a>.</span></div>';
      } catch (e) {
        toast('bad', 'Error al actualizar', mensajeError(e));
        cargando(btn, false);
      } finally {
        st.guardando = false;
      }
    }

    iniciarCarta();
    var hintExcel = 'Actualiza de forma masiva la <b>fecha de carga</b>, el <b>estatus</b> y las <b>notas</b> de registros existentes buscando por <b>NUR</b> (y <b>CPT</b>).';
    var hintCarta = 'Sube una carta en <b>PDF</b>, <b>Excel</b> (.xlsx, .xls, .csv) o <b>Word</b> (.docx) para identificar claves, descargar la tabla y marcar los cerrados.';
    var hintEl = $('#act-hint');
    function setModoAct(modo) {
      $$('[data-act-modo]', $('#view-actualizar')).forEach(function (b) { b.setAttribute('aria-selected', b.dataset.actModo === modo ? 'true' : 'false'); });
      $('#actualizar-wrap').hidden = modo !== 'excel';
      $('#carta-wrap').hidden = modo !== 'carta';
      if (hintEl) hintEl.innerHTML = modo === 'carta' ? hintCarta : hintExcel;
    }
    $$('[data-act-modo]', $('#view-actualizar')).forEach(function (btn) {
      btn.addEventListener('click', function () { setModoAct(btn.dataset.actModo); });
    });
    if (state.vista) setModoAct('carta');
  }

  /* ---------- Carta de agregado (lector de PDF, Excel o Word) ---------- */
  async function extraerTextoDocx(buf) {
    var u8 = new Uint8Array(buf);
    var dv = new DataView(buf);
    var eocd = -1;
    for (var i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('El archivo Word (.docx) no tiene un formato válido.');
    var cdOffset = dv.getUint32(eocd + 16, true);
    var cdCount = dv.getUint16(eocd + 10, true);
    var pos = cdOffset;
    var dec = new TextDecoder('utf-8');
    for (var k = 0; k < cdCount; k++) {
      if (dv.getUint32(pos, true) !== 0x02014b50) break;
      var compMethod = dv.getUint16(pos + 10, true);
      var compSize = dv.getUint32(pos + 20, true);
      var nameLen = dv.getUint16(pos + 28, true);
      var extraLen = dv.getUint16(pos + 30, true);
      var commLen = dv.getUint16(pos + 32, true);
      var lfhOff = dv.getUint32(pos + 42, true);
      var fileName = dec.decode(u8.subarray(pos + 46, pos + 46 + nameLen));
      if (fileName.toLowerCase() === 'word/document.xml') {
        var lfhNameLen = dv.getUint16(lfhOff + 26, true);
        var lfhExtraLen = dv.getUint16(lfhOff + 28, true);
        var dataStart = lfhOff + 30 + lfhNameLen + lfhExtraLen;
        var compBytes = u8.subarray(dataStart, dataStart + compSize);
        var xmlTxt = '';
        if (compMethod === 0) {
          xmlTxt = dec.decode(compBytes);
        } else if (compMethod === 8 && window.DecompressionStream) {
          xmlTxt = await new Response(new Blob([compBytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
        } else {
          throw new Error('No se pudo descomprimir el contenido de Word en este navegador.');
        }
        var doc = new DOMParser().parseFromString(xmlTxt, 'text/xml');
        var ps = doc.getElementsByTagName('w:p');
        var out = [];
        for (var pi = 0; pi < ps.length; pi++) {
          var ts = ps[pi].getElementsByTagName('w:t');
          var line = '';
          for (var ti = 0; ti < ts.length; ti++) line += ts[ti].textContent + ' ';
          if (line.trim()) out.push(line.trim());
        }
        var tablas = [];
        var tbls = doc.getElementsByTagName('w:tbl');
        for (var tbi = 0; tbi < tbls.length; tbi++) {
          var trs = tbls[tbi].getElementsByTagName('w:tr');
          var tRows = [];
          for (var tri = 0; tri < trs.length; tri++) {
            var tcs = trs[tri].getElementsByTagName('w:tc');
            var rCells = [];
            for (var tci = 0; tci < tcs.length; tci++) {
              var cts = tcs[tci].getElementsByTagName('w:t');
              var cellTxt = '';
              for (var cti = 0; cti < cts.length; cti++) cellTxt += cts[cti].textContent + ' ';
              rCells.push(limpiar(cellTxt));
            }
            if (rCells.some(Boolean)) tRows.push(rCells);
          }
          if (tRows.length >= 2) tablas.push(tRows);
        }
        return { texto: out.join('\n'), tablas: tablas };
      }
      pos += 46 + nameLen + extraLen + commLen;
    }
    throw new Error('No se encontró contenido de texto en el archivo Word.');
  }

  var _ocrWorkerPromise = null;
  async function getOcrWorker() {
    if (!window.Tesseract) throw new Error('No se cargó el motor OCR (Tesseract.js).');
    if (!_ocrWorkerPromise) {
      _ocrWorkerPromise = window.Tesseract.createWorker('spa+eng', 1, {
        errorHandler: function () {}
      }).catch(function (err) {
        _ocrWorkerPromise = null;
        throw err;
      });
    }
    return _ocrWorkerPromise;
  }

  function limpiarCanvasOCR(canvas) {
    var ctx = canvas.getContext('2d', { willReadFrequently: true });
    var img = ctx.getImageData(0, 0, canvas.width, canvas.height);
    var d = img.data;
    // Canal mínimo RGB: elimina marcas de agua/sellos pastel (>175) sin borrar texto negro ni cifras/$ azules
    for (var i = 0; i < d.length; i += 4) {
      var m = Math.min(d[i], d[i + 1], d[i + 2]);
      var v = m > 175 ? 255 : Math.max(0, Math.min(255, Math.round((m - 30) * 1.45)));
      d[i] = v; d[i + 1] = v; d[i + 2] = v; d[i + 3] = 255;
    }
    ctx.putImageData(img, 0, 0);
    return canvas;
  }

  async function ocrCanvasToItems(canvas, scale) {
    var worker = await getOcrWorker();
    var res = await worker.recognize(canvas);
    var words = (res && res.data && res.data.words) ? res.data.words : [];
    var sc = scale || 1;
    var h = canvas.height;
    return words.filter(function (w) {
      return w && w.text && w.text.trim() && w.bbox;
    }).map(function (w) {
      var x0 = w.bbox.x0 / sc;
      var x1 = w.bbox.x1 / sc;
      var y0 = w.bbox.y0 / sc;
      var y1 = w.bbox.y1 / sc;
      return {
        str: w.text.trim(),
        width: Math.max(1, x1 - x0),
        height: Math.max(4, y1 - y0),
        transform: [1, 0, 0, 1, x0, (h / sc) - y1]
      };
    });
  }

  async function extraerContenidoCarta(file, onProgress) {
    var ext = (file.name.split('.').pop() || '').toLowerCase();
    var buf = await file.arrayBuffer();
    if (ext === 'pdf') {
      if (!window.pdfjsLib) throw new Error('No se cargó la librería de PDF.');
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';
      var pdf = await window.pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise;
      var paginas = [];
      var tablasPdf = [];

      function esLineaHeader(txt) {
        var n = norm(txt);
        var hits = ['CODIGO', 'CLAVE', 'PROVEEDOR', 'DESCRIPCION', 'CALLMED', 'SUBTOTAL', 'TOTAL', 'COSTO', 'PRECIO', 'IVA', 'NUR', 'CPT', 'CONTRARRECIBO'].filter(function (k) {
          return n.indexOf(k) >= 0;
        });
        return hits.length >= 2;
      }
      function agruparLineas(items) {
        var byY = {};
        items.forEach(function (it) {
          if (!it.str || !it.str.trim()) return;
          var y = Math.round((it.transform ? it.transform[5] : 0) / 3) * 3;
          var x = it.transform ? it.transform[4] : 0;
          if (!byY[y]) byY[y] = [];
          byY[y].push({ x: x, xEnd: x + (it.width || 0), s: it.str });
        });
        return Object.keys(byY).map(Number).sort(function (a, b) { return b - a; }).map(function (y) {
          var arr = byY[y].sort(function (a, b) { return a.x - b.x; });
          var cells = [], cur = null;
          arr.forEach(function (it) {
            if (!cur) {
              cur = { x0: it.x, x1: it.xEnd, s: it.s };
            } else if ((it.x - cur.x1) > 14) {
              if (limpiar(cur.s)) cells.push({ x0: cur.x0, x1: cur.x1, s: limpiar(cur.s) });
              cur = { x0: it.x, x1: it.xEnd, s: it.s };
            } else {
              cur.s += (cur.s && !cur.s.endsWith('-') ? ' ' : '') + it.s;
              cur.x1 = Math.max(cur.x1, it.xEnd);
            }
          });
          if (cur && limpiar(cur.s)) cells.push({ x0: cur.x0, x1: cur.x1, s: limpiar(cur.s) });
          return { y: y, cells: cells, items: arr, texto: cells.map(function (c) { return c.s; }).join(' ') };
        }).filter(function (ln) { return ln.cells.length > 0; });
      }

      function unionInteligenteCelda(cellItems, opts) {
        if (!cellItems || !cellItems.length) return '';
        var sorted = cellItems.slice().sort(function (a, b) {
          return (Math.abs(b.y - a.y) > 3) ? (b.y - a.y) : (a.x - b.x);
        });
        var lines = [];
        var curY = sorted[0].y;
        var curLine = [];
        sorted.forEach(function (it) {
          if (Math.abs(it.y - curY) > 3) {
            lines.push(curLine);
            curLine = [it];
            curY = it.y;
          } else {
            curLine.push(it);
          }
        });
        if (curLine.length) lines.push(curLine);

        var lineTexts = lines.map(function (arr) {
          var s = '';
          arr.forEach(function (it) {
            var tok = String(it.s || '');
            if (!tok.trim()) return;
            s += (s && !s.endsWith('-') ? ' ' : '') + tok.trim();
          });
          return limpiar(s);
        }).filter(Boolean);

        if (!lineTexts.length) return '';
        var isDesc = opts && opts.isDesc;
        var isCode = opts && opts.isCode;
        var out = lineTexts[0];
        for (var i = 1; i < lineTexts.length; i++) {
          var nxt = lineTexts[i];
          if (out.endsWith('-')) {
            out = out + nxt;
          } else if (isDesc) {
            out = out + ' ' + nxt;
          } else if (isCode && !/\s/.test(out) && !/\s/.test(nxt) && /^[A-Z0-9\-_]+$/i.test(out) && /^[A-Z0-9\-_]+$/i.test(nxt)) {
            out = out + nxt;
          } else if (/[A-ZÁÉÍÓÚÑ0-9]$/i.test(out) && /^[A-ZÁÉÍÓÚÑ0-9]{1,4}$/i.test(nxt) && !/^(DE|LA|EL|EN|CON|POR|SIN|IVA|NO|SI|Y|O|A|AL|DEL)$/i.test(nxt)) {
            out = out + nxt;
          } else {
            out = out + ' ' + nxt;
          }
        }
        return limpiar(out);
      }

      function colapsarColumnasFantasma(rows) {
        if (!rows || rows.length < 2) return rows;
        var cols = rows[0].length;
        var keep = rows.map(function (r) { return r.slice(); });

        // 1. Fusionar columna de solo "$" con la columna siguiente de monto
        for (var c = 0; c < cols - 1; c++) {
          var soloSigno = true;
          var tieneSigno = false;
          for (var r = 1; r < keep.length; r++) {
            var v = String(keep[r][c] || '').trim();
            if (!v) continue;
            if (v === '$') tieneSigno = true;
            else { soloSigno = false; break; }
          }
          if (soloSigno && tieneSigno) {
            for (var r2 = 1; r2 < keep.length; r2++) {
              if (keep[r2][c] === '$' && keep[r2][c + 1]) {
                keep[r2][c + 1] = '$ ' + keep[r2][c + 1].replace(/^\$\s*/, '');
                keep[r2][c] = '';
              }
            }
            if (keep[0][c] && !keep[0][c + 1]) {
              keep[0][c + 1] = keep[0][c];
              keep[0][c] = '';
            }
          }
        }

        // 2. Fusionar columnas adyacentes sin traslape en filas de datos cuando una no tiene encabezado
        for (var c2 = 0; c2 < cols - 1; c2++) {
          var h1 = String(keep[0][c2] || '').trim();
          var h2 = String(keep[0][c2 + 1] || '').trim();
          if (h1 && h2) continue;
          var sinTraslape = true;
          for (var r3 = 1; r3 < keep.length; r3++) {
            if (keep[r3][c2] && keep[r3][c2 + 1]) { sinTraslape = false; break; }
          }
          if (sinTraslape) {
            for (var r4 = 0; r4 < keep.length; r4++) {
              keep[r4][c2] = limpiar((keep[r4][c2] || '') + ' ' + (keep[r4][c2 + 1] || ''));
              keep[r4][c2 + 1] = '';
            }
          }
        }

        // 3. Eliminar columnas completamente vacías
        var activeCols = [];
        for (var c3 = 0; c3 < cols; c3++) {
          var hasVal = keep.some(function (r) { return !!String(r[c3] || '').trim(); });
          if (hasVal) activeCols.push(c3);
        }
        return keep.map(function (r) {
          return activeCols.map(function (idx) { return r[idx] || ''; });
        }).filter(function (r) { return r.some(Boolean); });
      }

      function extraerGridPdf(opList, items, pageView) {
        var OPS = window.pdfjsLib.OPS;
        var stack = [];
        var ctm = [1, 0, 0, 1, 0, 0];
        function mul(a, b) {
          return [
            a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1],
            a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3],
            a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5]
          ];
        }
        function pt(x, y) { return [ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5]]; }
        var vSegs = [], hSegs = [];
        function addSeg(x1, y1, x2, y2) {
          if (Math.abs(x1 - x2) < 2 && Math.abs(y2 - y1) > 8) vSegs.push({ x: (x1 + x2) / 2, y0: Math.min(y1, y2), y1: Math.max(y1, y2) });
          else if (Math.abs(y1 - y2) < 2 && Math.abs(x2 - x1) > 15) hSegs.push({ y: (y1 + y2) / 2, x0: Math.min(x1, x2), x1: Math.max(x1, x2) });
        }
        for (var i = 0; i < opList.fnArray.length; i++) {
          var fn = opList.fnArray[i], args = opList.argsArray[i];
          if (fn === OPS.save) stack.push(ctm.slice());
          else if (fn === OPS.restore) { if (stack.length) ctm = stack.pop(); }
          else if (fn === OPS.transform) ctm = mul(ctm, args);
          else if (fn === OPS.constructPath && args && args[0] && args[1]) {
            var ops = args[0], coords = args[1], ci = 0, cur = [0, 0], start = [0, 0];
            for (var oi = 0; oi < ops.length; oi++) {
              var op = ops[oi];
              if (op === OPS.moveTo) { cur = pt(coords[ci], coords[ci + 1]); start = cur; ci += 2; }
              else if (op === OPS.lineTo) { var np = pt(coords[ci], coords[ci + 1]); addSeg(cur[0], cur[1], np[0], np[1]); cur = np; ci += 2; }
              else if (op === OPS.curveTo) { cur = pt(coords[ci + 4], coords[ci + 5]); ci += 6; }
              else if (op === OPS.curveTo2 || op === OPS.curveTo3) { cur = pt(coords[ci + 2], coords[ci + 3]); ci += 4; }
              else if (op === OPS.closePath) { addSeg(cur[0], cur[1], start[0], start[1]); cur = start; }
              else if (op === OPS.rectangle) {
                var p1 = pt(coords[ci], coords[ci + 1]), p2 = pt(coords[ci] + coords[ci + 2], coords[ci + 1] + coords[ci + 3]);
                addSeg(p1[0], p1[1], p2[0], p1[1]); addSeg(p2[0], p1[1], p2[0], p2[1]);
                addSeg(p2[0], p2[1], p1[0], p2[1]); addSeg(p1[0], p2[1], p1[0], p1[1]);
                ci += 4;
              }
            }
          }
        }
        function cluster(vals, tol) {
          vals.sort(function (a, b) { return a - b; });
          var out = [];
          vals.forEach(function (v) {
            if (!out.length || Math.abs(v - out[out.length - 1]) > tol) out.push(v);
          });
          return out;
        }
        if (vSegs.length < 3 || hSegs.length < 3) return null;
        var pageW = pageView ? Math.abs(pageView[2] - pageView[0]) : 612;
        var pageH = pageView ? Math.abs(pageView[3] - pageView[1]) : 792;
        // Descartar marcos exteriores decorativos de página (> 92% del alto/ancho en bordes)
        var vFiltered = vSegs.filter(function (s) {
          var esMarco = (s.y1 - s.y0) > pageH * 0.92 && (s.x < pageW * 0.05 || s.x > pageW * 0.95);
          return !esMarco;
        });
        var hFiltered = hSegs.filter(function (s) {
          var esMarco = (s.x1 - s.x0) > pageW * 0.92 && (s.y < pageH * 0.05 || s.y > pageH * 0.95);
          return !esMarco;
        });
        if (vFiltered.length >= 3) vSegs = vFiltered;
        if (hFiltered.length >= 3) hSegs = hFiltered;

        var xs = cluster(vSegs.map(function (s) { return s.x; }), 4);
        var ys = cluster(hSegs.map(function (s) { return s.y; }), 4).sort(function (a, b) { return b - a; });
        if (xs.length < 3 || ys.length < 3) return null;
        // Si hay celdas gigantes sin divisores horizontales (ej. > 220pt de alto con pocos renglones), ceder paso a agrupación por coordenadas
        var tieneCeldaGigante = false;
        for (var yr = 0; yr < ys.length - 1; yr++) {
          if ((ys[yr] - ys[yr + 1]) > 220) { tieneCeldaGigante = true; break; }
        }
        if (tieneCeldaGigante && ys.length <= 4) return null;

        var minX = xs[0] - 4, maxX = xs[xs.length - 1] + 4, maxY = ys[0] + 4, minY = ys[ys.length - 1] - 4;
        var grid = [];
        for (var r = 0; r < ys.length - 1; r++) {
          var rowArr = [];
          for (var c = 0; c < xs.length - 1; c++) rowArr.push([]);
          grid.push(rowArr);
        }
        items.forEach(function (it) {
          if (!it.str || !it.str.trim()) return;
          var x = (it.transform ? it.transform[4] : 0) + (it.width || 0) * 0.25;
          var y = (it.transform ? it.transform[5] : 0) + (it.height || 8) * 0.3;
          if (x < minX || x > maxX || y < minY || y > maxY) return;
          var ri = -1, ci2 = -1;
          for (var r = 0; r < ys.length - 1; r++) { if (y <= ys[r] + 3 && y >= ys[r + 1] - 3) { ri = r; break; } }
          for (var c = 0; c < xs.length - 1; c++) { if (x >= xs[c] - 3 && x <= xs[c + 1] + 3) { ci2 = c; break; } }
          if (ri >= 0 && ci2 >= 0) grid[ri][ci2].push({ x: it.transform[4], y: it.transform[5], s: it.str });
        });
        var rawRows = grid.filter(function (rowArr) {
          return rowArr.some(function (cellItems) { return cellItems.length > 0; });
        });
        if (rawRows.length < 2) return null;
        var headerRow = rawRows[0].map(function (cellItems) {
          return unionInteligenteCelda(cellItems, { isDesc: false, isCode: false });
        });
        var rowsOut = [headerRow];
        for (var ri2 = 1; ri2 < rawRows.length; ri2++) {
          rowsOut.push(rawRows[ri2].map(function (cellItems, colIdx) {
            var hTxt = String(headerRow[colIdx] || '');
            var isDescCol = /DESCRIPCI|ESTUDIO|CONCEPTO|NOMBRE/i.test(hTxt);
            var isCodeCol = /CPT|CODIGO|CLAVE|ID\b|RFC|FOLIO/i.test(hTxt);
            return unionInteligenteCelda(cellItems, { isDesc: isDescCol, isCode: isCodeCol });
          }));
        }
        rowsOut = colapsarColumnasFantasma(rowsOut);
        return rowsOut.length >= 2 ? rowsOut : null;
      }

      for (var p = 1; p <= pdf.numPages; p++) {
        var page = await pdf.getPage(p);
        var tc = await page.getTextContent();
        var opList = await page.getOperatorList();
        var itemsPdf = tc.items || [];
        var rawTextLen = itemsPdf.map(function (i) { return i.str || ''; }).join('').trim().length;
        var usadoOcr = false;

        if (rawTextLen < 25 && window.Tesseract) {
          if (onProgress) onProgress('Aplicando OCR de código abierto (página ' + p + ' de ' + pdf.numPages + ')…');
          var ocrScale = 2.6;
          var vp = page.getViewport({ scale: ocrScale });
          var cvs = document.createElement('canvas');
          cvs.width = Math.round(vp.width);
          cvs.height = Math.round(vp.height);
          await page.render({ canvasContext: cvs.getContext('2d'), viewport: vp }).promise;
          limpiarCanvasOCR(cvs);
          itemsPdf = await ocrCanvasToItems(cvs, ocrScale);
          usadoOcr = true;
        }

        var lineas = agruparLineas(itemsPdf);
        lineas.forEach(function (ln) { paginas.push(ln.texto); });
        if (!usadoOcr) {
          var gridRows = extraerGridPdf(opList, itemsPdf, page.view);
          if (gridRows) { tablasPdf.push(gridRows); continue; }
        }

        // Detectar inicio de tabla por encabezados
        var hIdx = -1;
        for (var li = 0; li < lineas.length; li++) {
          if (esLineaHeader(lineas[li].texto)) { hIdx = li; break; }
        }
        if (hIdx >= 0) {
          // Reunir todas las líneas del bloque de encabezado (1 arriba y hasta 2 abajo dentro de 22pt)
          var hTop = hIdx, hBot = hIdx;
          if (hTop > 0 && Math.abs(lineas[hTop - 1].y - lineas[hTop].y) <= 18 && !/\d{4,}|\$\s*\d/.test(lineas[hTop - 1].texto)) hTop--;
          while (hBot + 1 < lineas.length && Math.abs(lineas[hBot].y - lineas[hBot + 1].y) <= 18 && !/\$\s*\d|\d{4,}/.test(lineas[hBot + 1].texto)) hBot++;

          // Agrupar todas las celdas del bloque de encabezado por su posición X (tolerancia 25pt)
          var hClusters = [];
          for (var hi = hTop; hi <= hBot; hi++) {
            lineas[hi].cells.forEach(function (c) {
              var cx = (c.x0 + c.x1) / 2;
              var match = hClusters.filter(function (cl) {
                return !(c.x1 < cl.x0 - 8 || c.x0 > cl.x1 + 8);
              })[0];
              if (match) {
                match.s = limpiar(match.s + (match.s.endsWith('CALL') && c.s === 'MED' ? '' : ' ') + c.s);
                match.x0 = Math.min(match.x0, c.x0);
                match.x1 = Math.max(match.x1, c.x1);
                match.cx = (match.x0 + match.x1) / 2;
              } else {
                hClusters.push({ x0: c.x0, x1: c.x1, cx: cx, s: c.s });
              }
            });
          }
          var hCells = hClusters.sort(function (a, b) { return a.x0 - b.x0; });
          var dataStart = hBot + 1;
          // Límites X entre columnas
          var bounds = [0];
          for (var bi = 0; bi < hCells.length - 1; bi++) {
            bounds.push((hCells[bi].x1 + hCells[bi + 1].x0) / 2);
          }
          bounds.push(Infinity);
          function colParaX(cx) {
            for (var ci = 0; ci < hCells.length; ci++) {
              if (cx >= bounds[ci] && cx < bounds[ci + 1]) return ci;
            }
            return hCells.length - 1;
          }

          var headersOut = hCells.map(function (c) { return c.s; });
          var rawDataLines = [];
          var lastY = lineas[dataStart - 1].y;
          for (var di = dataStart; di < lineas.length; di++) {
            var ln = lineas[di];
            if (/^(ATENTAMENTE|OBSERVACIONES|NOTA:|FIRMA|TEL\.|DIRECCI[ÓO]N)/i.test(ln.texto)) break;
            if ((lastY - ln.y) > 45 && rawDataLines.length > 0) break;
            lastY = ln.y;
            var colBuckets = hCells.map(function () { return []; });
            var rowTexts = hCells.map(function () { return ''; });
            ln.items.forEach(function (it) {
              var ci = colParaX((it.x + it.xEnd) / 2);
              colBuckets[ci].push(it);
              rowTexts[ci] = limpiar(rowTexts[ci] ? (rowTexts[ci] + (rowTexts[ci].endsWith('-') ? '' : ' ') + it.s) : it.s);
            });
            if (!rowTexts.some(Boolean)) continue;
            var tieneCol0 = !!rowTexts[0];
            var tieneImporte = /\$\s*\d|\d+\.\d{2}/.test(rowTexts[rowTexts.length - 1] || '');
            rawDataLines.push({ y: ln.y, colBuckets: colBuckets, isAnchor: tieneCol0 || tieneImporte });
          }

          var tRows = [headersOut];
          var anchorIndices = [];
          rawDataLines.forEach(function (dl, idx) { if (dl.isAnchor) anchorIndices.push(idx); });

          if (anchorIndices.length > 0) {
            // Agrupar renglones de continuación al registro ancla más cercano en Y
            var groups = anchorIndices.map(function () {
              return hCells.map(function () { return []; });
            });
            rawDataLines.forEach(function (dl) {
              var bestG = 0, bestDist = Infinity;
              for (var gi = 0; gi < anchorIndices.length; gi++) {
                var dY = Math.abs(rawDataLines[anchorIndices[gi]].y - dl.y);
                if (dY < bestDist) { bestDist = dY; bestG = gi; }
              }
              for (var ci = 0; ci < hCells.length; ci++) {
                if (dl.colBuckets[ci].length) {
                  Array.prototype.push.apply(groups[bestG][ci], dl.colBuckets[ci]);
                }
              }
            });
            groups.forEach(function (gCols) {
              var outRow = gCols.map(function (cellItems, colIdx) {
                var hTxt = String(headersOut[colIdx] || '');
                var isDescCol = /DESCRIPCI|ESTUDIO|CONCEPTO|NOMBRE/i.test(hTxt);
                var isCodeCol = /CPT|CODIGO|CLAVE|ID\b|RFC|FOLIO/i.test(hTxt);
                return unionInteligenteCelda(cellItems, { isDesc: isDescCol, isCode: isCodeCol });
              });
              if (outRow.some(Boolean)) tRows.push(outRow);
            });
          } else {
            rawDataLines.forEach(function (dl) {
              var outRow = dl.colBuckets.map(function (cellItems, colIdx) {
                var hTxt = String(headersOut[colIdx] || '');
                var isDescCol = /DESCRIPCI|ESTUDIO|CONCEPTO|NOMBRE/i.test(hTxt);
                var isCodeCol = /CPT|CODIGO|CLAVE|ID\b|RFC|FOLIO/i.test(hTxt);
                return unionInteligenteCelda(cellItems, { isDesc: isDescCol, isCode: isCodeCol });
              });
              if (outRow.some(Boolean)) tRows.push(outRow);
            });
          }
          tRows = colapsarColumnasFantasma(tRows);
          if (tRows.length >= 2) tablasPdf.push(tRows);
        }
      }

      // Continuidad multipágina: consolidar tablas consecutivas del mismo ancho omitiendo encabezados repetidos
      var tablasConsolidadas = [];
      tablasPdf.forEach(function (t) {
        if (!t || !t.length) return;
        var prev = tablasConsolidadas.length ? tablasConsolidadas[tablasConsolidadas.length - 1] : null;
        if (prev && prev[0].length === t[0].length) {
          var hPrev = prev[0].join('|').toUpperCase();
          var hCur = t[0].join('|').toUpperCase();
          var startRow = (hPrev === hCur || esLineaHeader(t[0].join(' '))) ? 1 : 0;
          for (var ri = startRow; ri < t.length; ri++) prev.push(t[ri]);
        } else {
          tablasConsolidadas.push(t);
        }
      });
      return { texto: paginas.join('\n'), tablas: tablasConsolidadas };
    }
    if (ext === 'docx') {
      return await extraerTextoDocx(buf);
    }
    if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') {
      if (!window.XLSX) throw new Error('No se cargó la librería de Excel.');
      var wb = XLSX.read(buf, { type: 'array' });
      var partes = [];
      var tablas = [];
      wb.SheetNames.forEach(function (n) {
        var rows = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '' })
          .map(function (r) { return r.map(function (c) { return limpiar(c); }); })
          .filter(function (r) { return r.some(Boolean); });
        if (rows.length >= 2) tablas.push(rows);
        rows.forEach(function (r) {
          var s = r.filter(Boolean).join(' ');
          if (s) partes.push(s);
        });
      });
      return { texto: partes.join('\n'), tablas: tablas };
    }
    if (ext === 'png' || ext === 'jpg' || ext === 'jpeg' || ext === 'webp' || ext === 'bmp') {
      if (onProgress) onProgress('Aplicando OCR de código abierto a la imagen…');
      var blobUrl = URL.createObjectURL(file);
      try {
        var imgEl = await new Promise(function (resolve, reject) {
          var im = new Image();
          im.onload = function () { resolve(im); };
          im.onerror = function () { reject(new Error('No se pudo leer la imagen.')); };
          im.src = blobUrl;
        });
        var scImg = imgEl.naturalWidth < 1400 ? Math.min(3, 1600 / Math.max(1, imgEl.naturalWidth)) : 1;
        var cImg = document.createElement('canvas');
        cImg.width = Math.round(imgEl.naturalWidth * scImg);
        cImg.height = Math.round(imgEl.naturalHeight * scImg);
        cImg.getContext('2d').drawImage(imgEl, 0, 0, cImg.width, cImg.height);
        limpiarCanvasOCR(cImg);
        var normScale = cImg.width / 612;
        var ocrItems = await ocrCanvasToItems(cImg, normScale);
        // Reutilizar el mismo extractor tabular por coordenadas
        var byY = {};
        ocrItems.forEach(function (it) {
          var y = Math.round(it.transform[5] / 3) * 3;
          var x = it.transform[4];
          if (!byY[y]) byY[y] = [];
          byY[y].push({ x: x, xEnd: x + it.width, s: it.str });
        });
        var lineasImg = Object.keys(byY).map(Number).sort(function (a, b) { return b - a; }).map(function (y) {
          var arr = byY[y].sort(function (a, b) { return a.x - b.x; });
          return { y: y, items: arr, texto: arr.map(function (i) { return i.s; }).join(' ') };
        });
        return { texto: lineasImg.map(function (l) { return l.texto; }).join('\n'), tablas: [] };
      } finally {
        URL.revokeObjectURL(blobUrl);
      }
    }
    throw new Error('Formato no compatible. Sube un PDF, imagen (.png, .jpg), Excel (.xlsx, .xls, .csv) o Word (.docx).');
  }

  var CARTERAS_CONOCIDAS = ['BANRURAL', 'INDEP', 'LYF', 'CNBV', 'BANCOMEXT', 'PEMEX', 'CFE', 'IMSS', 'ISSSTE', 'NAFIN', 'BANOBRAS', 'SHCP', 'SAT', 'FIRA', 'SAE'];

  function extraerMetaCarta(texto, filename) {
    var t = String(texto || '');
    var meta = { proveedor: '', rfc: '', fecha: '', cartera: '', asunto: '' };
    var mRfc = t.toUpperCase().match(/\b([A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3})\b/);
    if (mRfc) meta.rfc = mRfc[1];
    var mFec = t.match(/\b(\d{1,2}\s+de\s+(?:enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre)\s+de\s+\d{4}|\d{1,2}[/-]\d{1,2}[/-]\d{2,4})\b/i);
    if (mFec) meta.fecha = mFec[1].trim();
    var mAsu = t.match(/(?:ASUNTO|REF\.?|REFERENCIA)\s*[:\-]\s*(.+)/i);
    if (mAsu) meta.asunto = limpiar(mAsu[1]).slice(0, 120);
    var mProv = t.match(/(?:PROVEEDOR|HOSPITAL|CL[ÍI]NICA|RAZ[ÓO]N SOCIAL|LABORATORIO)\s*[:\-]\s*(.+)/i);
    if (mProv) {
      meta.proveedor = limpiar(mProv[1]).slice(0, 120);
    } else {
      var lns = t.split(/\r?\n/).slice(0, 15);
      for (var i = 0; i < lns.length; i++) {
        if (/\b(HOSPITAL|CL[ÍI]NICA|LABORATORIO|CENTRO M[ÉE]DICO|S\.A\.|S\.C\.)\b/i.test(lns[i])) {
          meta.proveedor = limpiar(lns[i]).slice(0, 120);
          break;
        }
      }
    }
    var mCart = t.match(/(?:CARTERA|CLIENTE|CONVENIO)\s*[:\-]\s*([A-Z0-9\s\-_]{2,40})/i);
    if (mCart) {
      meta.cartera = limpiar(mCart[1].split(/\r?\n/)[0]).slice(0, 40).toUpperCase();
    } else {
      var comb = (t + ' ' + (filename || '')).toUpperCase();
      for (var ci = 0; ci < CARTERAS_CONOCIDAS.length; ci++) {
        if (comb.indexOf(CARTERAS_CONOCIDAS[ci]) >= 0) { meta.cartera = CARTERAS_CONOCIDAS[ci]; break; }
      }
    }
    return meta;
  }

  function splitCodigosApilados(val) {
    var s = limpiar(val);
    if (!s) return [''];
    if (/[;|]/.test(s)) {
      var p1 = s.split(/[;|]/).map(limpiar).filter(Boolean);
      if (p1.length > 1) return p1;
    }
    if (s.indexOf(',') >= 0) {
      var p2 = s.split(',').map(limpiar).filter(Boolean);
      if (p2.length > 1 && p2.every(function (x) { return x.indexOf(' ') < 0 && x.length <= 25; })) return p2;
    }
    return [s];
  }

  function extraerClavesCarta(texto, tablas) {
    var t = String(texto || '').toUpperCase();
    var vistos = {};
    var claves = [];
    function addTok(tok) {
      tok = limpiar(tok).toUpperCase();
      if (tok.length >= 4 && !vistos[tok]) { vistos[tok] = true; claves.push(tok); }
    }
    (tablas || []).forEach(function (tbl) {
      tbl.forEach(function (row) {
        row.forEach(function (cell) {
          splitCodigosApilados(cell).forEach(function (part) {
            if (/^[A-Z0-9-]{4,25}$/i.test(part) && /\d/.test(part)) addTok(part);
          });
        });
      });
    });
    // Números de 4 a 20 dígitos (NUR, contrarrecibo, CPT numérico, ticket)
    var mNum = t.match(/\b\d{4,20}\b/g) || [];
    // Códigos alfanuméricos de 4 a 25 caracteres con al menos un dígito (CPT o ID Ticket)
    var mAlf = t.match(/\b(?=[A-Z0-9-]{4,25}\b)[A-Z0-9-]*\d[A-Z0-9-]*\b/g) || [];
    mNum.concat(mAlf).forEach(addTok);
    return claves.slice(0, 200);
  }

  function leerTablaBI(buf) {
    if (!window.XLSX) throw new Error('No se cargó la librería de Excel.');
    var wb = XLSX.read(buf, { type: 'array' });
    var map = {};
    var totalFilas = 0;
    wb.SheetNames.forEach(function (shName) {
      var rows = XLSX.utils.sheet_to_json(wb.Sheets[shName], { header: 1, defval: '' });
      var hIdx = -1, cols = {};
      var limite = Math.min(rows.length, 30);
      for (var r = 0; r < limite; r++) {
        var row = rows[r] || [];
        var cMap = {};
        row.forEach(function (cell, idx) {
          var h = norm(cell);
          if (!h) return;
          if ((h.indexOf('CALLMED') >= 0 && (h.indexOf('COD') >= 0 || h.indexOf('CPT') >= 0 || h.indexOf('CLAVE') >= 0)) && cMap.cod_callmed == null) cMap.cod_callmed = idx;
          else if (h.indexOf('CALLMED') >= 0 && h.indexOf('DESC') >= 0 && cMap.desc_callmed == null) cMap.desc_callmed = idx;
          else if ((h.indexOf('PROV') >= 0) && (h.indexOf('COD') >= 0 || h.indexOf('CLAVE') >= 0) && cMap.cod_prov == null) cMap.cod_prov = idx;
          else if (h.indexOf('PROV') >= 0 && h.indexOf('DESC') >= 0 && cMap.desc_prov == null) cMap.desc_prov = idx;
          else if (h.indexOf('SUBTOTAL') >= 0 && cMap.subtotal == null) cMap.subtotal = idx;
          else if ((h.indexOf('SERIVICIO') >= 0 || h.indexOf('SERVICIO') >= 0) && cMap.tipo == null) cMap.tipo = idx;
        });
        if (cMap.cod_callmed != null && (cMap.desc_prov != null || cMap.subtotal != null)) {
          hIdx = r; cols = cMap; break;
        }
      }
      if (hIdx < 0) return;
      for (var i = hIdx + 1; i < rows.length; i++) {
        var dr = rows[i] || [];
        var rawCod = limpiar(dr[cols.cod_callmed]).toUpperCase();
        if (!rawCod) continue;
        var item = {
          cod_callmed: rawCod,
          desc_callmed: cols.desc_callmed != null ? limpiar(dr[cols.desc_callmed]) : '',
          cod_prov: cols.cod_prov != null ? limpiar(dr[cols.cod_prov]) : '',
          desc_prov: cols.desc_prov != null ? limpiar(dr[cols.desc_prov]) : '',
          subtotal: cols.subtotal != null ? dr[cols.subtotal] : ''
        };
        splitCodigosApilados(rawCod).forEach(function (cod) {
          var k = norm(cod);
          if (k && !map[k]) { map[k] = item; totalFilas++; }
        });
      }
    });
    return { map: map, total: totalFilas };
  }

  function formatoMonedaBI(v) {
    if (v === '' || v == null) return '—';
    var n = typeof v === 'number' ? v : Number(String(v).replace(/[$,\s]/g, ''));
    if (!isFinite(n)) return esc(String(v));
    return '$' + n.toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function abrirIdbOneDrive() {
    return new Promise(function (resolve, reject) {
      if (!window.indexedDB) { reject(new Error('IndexedDB no disponible')); return; }
      var req = indexedDB.open('agr-onedrive', 1);
      req.onupgradeneeded = function () { req.result.createObjectStore('handles'); };
      req.onsuccess = function () { resolve(req.result); };
      req.onerror = function () { reject(req.error); };
    });
  }
  async function guardarHandleOneDrive(handle) {
    try {
      var db = await abrirIdbOneDrive();
      var tx = db.transaction('handles', 'readwrite');
      tx.objectStore('handles').put(handle, 'carteraDir');
    } catch (e) {}
  }
  async function leerHandleOneDrive() {
    try {
      var db = await abrirIdbOneDrive();
      return await new Promise(function (resolve) {
        var tx = db.transaction('handles', 'readonly');
        var rq = tx.objectStore('handles').get('carteraDir');
        rq.onsuccess = function () { resolve(rq.result || null); };
        rq.onerror = function () { resolve(null); };
      });
    } catch (e) { return null; }
  }

  function iniciarCarta() {
    var wrap = $('#carta-wrap');
    if (!wrap) return;
    wrap.innerHTML =
      '<div class="toolbar" style="align-items:end;margin-bottom:14px">' +
        '<div style="min-width:280px;flex:1;max-width:440px">' +
          '<label class="label">1. Selecciona el proveedor <span class="req">*</span></label>' +
          '<div class="combo" id="carta-prov-sel"></div>' +
        '</div>' +
        '<div class="row" style="gap:8px">' +
          (window.showDirectoryPicker ? '<button type="button" class="btn-ghost btn-sm" id="carta-od-btn">Carpeta Cartera (OneDrive)</button>' : '') +
          '<button type="button" class="btn-ghost btn-sm" id="carta-bi-btn">' + icon('i-upload') + 'Subir archivo BI (.xlsx)</button>' +
          '<input type="file" id="carta-bi-file" accept=".xlsx,.xls,.xlsm,.csv" hidden />' +
        '</div>' +
      '</div>' +
      '<div id="carta-bi-status" class="notice info" style="margin-bottom:12px" hidden></div>' +
      '<div class="dropzone" id="carta-drop" tabindex="0" role="button" aria-label="Subir Carta de Agregado" style="opacity:.45;pointer-events:none">' +
        icon('i-upload') +
        '<b id="carta-drop-title">Primero selecciona un proveedor arriba para habilitar la carga de la carta</b>' +
        '<span>Acepta PDF, Excel (.xlsx, .xls, .csv) o Word (.docx) para identificar las claves de ese proveedor y validar contra el archivo BI.</span>' +
        '<input type="file" id="carta-file" accept=".pdf,.xlsx,.xls,.csv,.docx,.png,.jpg,.jpeg,.webp" hidden />' +
      '</div>' +
      '<div id="carta-res" class="mt-16" hidden></div>';

    var st = { provId: null, nombre: '', meta: {}, tablas: [], claves: [], registros: [], seleccionados: {}, biNombre: '', biMap: null, biTotal: 0, dirHandle: null, guardando: false };
    var inp = $('#carta-file', wrap), drop = $('#carta-drop', wrap), resBox = $('#carta-res', wrap), dropTitle = $('#carta-drop-title', wrap);
    var biInp = $('#carta-bi-file', wrap), biStatus = $('#carta-bi-status', wrap);

    function pintarEstadoBI() {
      if (!st.biMap && !st.dirHandle) { biStatus.hidden = true; return; }
      biStatus.hidden = false;
      var partes = [];
      if (st.dirHandle) partes.push('Carpeta conectada: <b>' + esc(st.dirHandle.name) + '</b>');
      if (st.biMap) partes.push('Soporte BI cargado: <b>' + esc(st.biNombre) + '</b> (' + st.biTotal + ' claves)');
      else if (st.dirHandle) partes.push('<span class="muted">Sin archivo BI* en esta carpeta</span>');
      biStatus.innerHTML = icon('i-info') + '<span>' + partes.join(' · ') + '</span>';
    }

    async function cargarBIDesdeCarpeta(dirHandle) {
      if (!dirHandle) return;
      try {
        for await (var entry of dirHandle.values()) {
          if (entry.kind === 'file' && /^BI/i.test(entry.name) && /\.(xlsx|xls|xlsm|csv)$/i.test(entry.name)) {
            var file = await entry.getFile();
            var res = leerTablaBI(await file.arrayBuffer());
            st.biNombre = file.name;
            st.biMap = res.map;
            st.biTotal = res.total;
            pintarEstadoBI();
            if (st.registros.length) pintarCarta();
            return;
          }
        }
        pintarEstadoBI();
      } catch (e) {}
    }

    leerHandleOneDrive().then(async function (h) {
      if (!h) return;
      try {
        if ((await h.queryPermission({ mode: 'read' })) === 'granted') {
          st.dirHandle = h;
          await cargarBIDesdeCarpeta(h);
        }
      } catch (e) {}
    });

    var odBtn = $('#carta-od-btn', wrap);
    if (odBtn) odBtn.addEventListener('click', async function () {
      try {
        var h = await window.showDirectoryPicker({ mode: 'readwrite' });
        st.dirHandle = h;
        await guardarHandleOneDrive(h);
        await cargarBIDesdeCarpeta(h);
        toast('ok', 'Carpeta conectada', h.name + (st.biMap ? ' · BI cargado' : ''));
      } catch (e) {
        if (e && e.name !== 'AbortError') toast('bad', 'No se pudo abrir la carpeta', mensajeError(e));
      }
    });

    $('#carta-bi-btn', wrap).addEventListener('click', function () { biInp.click(); });
    biInp.addEventListener('change', async function () {
      var f = biInp.files && biInp.files[0];
      biInp.value = '';
      if (!f) return;
      try {
        var res = leerTablaBI(await f.arrayBuffer());
        if (!res.total) throw new Error('No se encontró la tabla BI (CODIGO CALLMED, DESCRIPCION PROVEEDOR, SUBTOTAL) en las primeras 30 filas.');
        st.biNombre = f.name;
        st.biMap = res.map;
        st.biTotal = res.total;
        pintarEstadoBI();
        toast('ok', 'Archivo BI cargado', f.name + ' · ' + res.total + ' claves');
        if (st.registros.length) pintarCarta();
      } catch (err) {
        toast('bad', 'No se pudo leer el archivo BI', mensajeError(err));
      }
    });

    Combo($('#carta-prov-sel', wrap), {
      catalog: 'proveedores',
      emptyLabel: 'Selecciona un proveedor…',
      onChange: function (v) {
        st.provId = v;
        var hab = !!v;
        drop.style.opacity = hab ? '' : '.45';
        drop.style.pointerEvents = hab ? '' : 'none';
        dropTitle.textContent = hab
          ? '2. Haz clic o arrastra aquí la Carta de Agregado (PDF, Excel o Word .docx)'
          : 'Primero selecciona un proveedor arriba para habilitar la carga de la carta';
        if (st.registros.length || !resBox.hidden) {
          st.registros = []; st.seleccionados = {}; resBox.hidden = true; resBox.innerHTML = '';
        }
      }
    });

    drop.addEventListener('click', function () { if (st.provId && !st.guardando) inp.click(); });
    drop.addEventListener('keydown', function (e) { if (st.provId && (e.key === 'Enter' || e.key === ' ') && !st.guardando) { e.preventDefault(); inp.click(); } });
    drop.addEventListener('dragover', function (e) { if (!st.provId) return; e.preventDefault(); drop.classList.add('is-drag'); });
    drop.addEventListener('dragleave', function () { drop.classList.remove('is-drag'); });
    drop.addEventListener('drop', function (e) {
      e.preventDefault(); drop.classList.remove('is-drag');
      if (st.provId && !st.guardando && e.dataTransfer.files && e.dataTransfer.files[0]) procesarCarta(e.dataTransfer.files[0]);
    });
    inp.addEventListener('change', function () {
      if (st.provId && inp.files && inp.files[0]) procesarCarta(inp.files[0]);
      inp.value = '';
    });

    async function procesarCarta(file) {
      if (!st.provId) { toast('bad', 'Falta proveedor', 'Primero selecciona un proveedor.'); return; }
      st.nombre = file.name;
      st.meta = {};
      st.tablas = [];
      st.claves = [];
      st.registros = [];
      st.seleccionados = {};
      resBox.hidden = false;
      resBox.innerHTML = '<div class="notice info"><span class="spinner" style="width:14px;height:14px"></span><span id="carta-prog">Leyendo <b>' + esc(file.name) + '</b> para <b>' + esc(nombreDe('proveedores', st.provId)) + '</b>…</span></div>';
      try {
        var cont = await extraerContenidoCarta(file, function (msg) {
          var pEl = $('#carta-prog', resBox);
          if (pEl) pEl.textContent = msg;
        });
        st.meta = extraerMetaCarta(cont.texto, file.name);
        st.tablas = cont.tablas || [];
        st.claves = extraerClavesCarta(cont.texto, st.tablas);
        if (!st.claves.length && !st.tablas.length) {
          throw new Error('No se detectaron claves ni tablas en el documento.');
        }

        var porId = {};
        for (var i = 0; i < st.claves.length; i += 35) {
          var chunk = st.claves.slice(i, i + 35);
          var orExpr = [
            'nur.in.(' + chunk.join(',') + ')',
            'contrarrecibo.in.(' + chunk.join(',') + ')',
            'cpt.in.(' + chunk.join(',') + ')',
            'id_ticket.in.(' + chunk.join(',') + ')'
          ].join(',');
          var r = await sb.from('v_agregados')
            .select('id,anio_surtido,mes_surtido,cliente,proveedor,contrarrecibo,id_ticket,nur,cpt,descripcion,tipo_servicio,fecha_solicitud,fecha_carga,estatus,estatus_operaciones')
            .eq('eliminado', false)
            .eq('proveedor_id', st.provId)
            .or(orExpr)
            .order('fecha_solicitud', { ascending: false });
          if (r.error) throw r.error;
          (r.data || []).forEach(function (row) { porId[row.id] = row; });
        }
        st.registros = Object.keys(porId).map(function (id) { return porId[id]; });
        pintarCarta();
      } catch (e) {
        resBox.innerHTML = '<div class="notice bad">' + icon('i-alert') + '<span><b>No se pudo procesar la carta.</b> ' + esc(e.message || e) + '</span></div>';
      }
    }

    function descargarTablaCarta() {
      if (!window.XLSX) { toast('bad', 'No se cargó la librería de Excel'); return; }
      var ext = st.formatoDesc === 'csv' ? 'csv' : 'xlsx';
      var base = st.nombre.replace(/\.[^.]+$/, '') || 'carta_agregado';
      var wb = XLSX.utils.book_new();
      if (st.tablas.length) {
        if (ext === 'csv') {
          var combinada = [];
          st.tablas.forEach(function (t) { combinada = combinada.concat(t); });
          XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(combinada), 'TABLA');
        } else {
          st.tablas.forEach(function (t, idx) {
            XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(t), st.tablas.length === 1 ? 'TABLA' : ('TABLA_' + (idx + 1)));
          });
        }
      } else {
        var aoa = [['CLAVE DETECTADA']].concat(st.claves.map(function (c) { return [c]; }));
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), 'CLAVES');
      }
      XLSX.writeFile(wb, base + '_convertido.' + ext, { bookType: ext });
      toast('ok', 'Tabla del archivo descargada', base + '_convertido.' + ext);
    }

    function pintarCarta() {
      var visibles = st.registros;
      var pendientesVis = visibles.filter(function (r) { return r.estatus !== ESTATUS.CARG; });
      var marcados = visibles.filter(function (r) { return !!st.seleccionados[r.id]; });
      var todosMarcados = pendientesVis.length > 0 && pendientesVis.every(function (r) { return !!st.seleccionados[r.id]; });

      var metaItems = [
        st.meta.proveedor && ('Proveedor detectado: <b>' + esc(st.meta.proveedor) + '</b>'),
        st.meta.cartera && ('Cartera: <b>' + esc(st.meta.cartera) + '</b>'),
        st.meta.rfc && ('RFC: <b class="mono">' + esc(st.meta.rfc) + '</b>'),
        st.meta.fecha && ('Fecha: <b>' + esc(st.meta.fecha) + '</b>')
      ].filter(Boolean);

      var html =
        '<div class="masivo-stats">' +
          '<b>' + esc(st.nombre) + '</b>' +
          '<span class="badge neutral">' + st.claves.length + ' claves detectadas</span>' +
          '<span class="badge ok">' + st.registros.length + ' registros en base</span>' +
          (st.tablas.length ? '<span class="badge info">' + st.tablas[0].length + ' filas de tabla extraídas</span>' : '') +
          '<span class="spacer"></span>' +
          '<button type="button" class="btn-ghost btn-sm" id="carta-limpiar">Quitar archivo</button>' +
        '</div>' +
        (metaItems.length ? '<div class="notice info mt-12">' + icon('i-info') + '<span>' + metaItems.join(' · ') + '</span></div>' : '');

      function renderPreviewTablaCarta() {
        if (!st.tablas || !st.tablas.length || !st.tablas[0].length) return '';
        var tbl = st.tablas[0];
        var hdr = tbl[0] || [];
        var maxPreview = 200;
        var bodyRows = tbl.slice(1, maxPreview + 1);
        return '<details class="mt-12">' +
          '<summary class="linkish" style="cursor:pointer;font-weight:600">Ver tabla extraída del archivo (' + Math.max(0, tbl.length - 1) + ' filas de datos)</summary>' +
          '<div class="table-wrap mt-8" style="max-height:320px;overflow:auto"><table class="grid"><thead><tr>' +
            hdr.map(function (h) { return '<th>' + esc(h || '—') + '</th>'; }).join('') +
          '</tr></thead><tbody>' +
            bodyRows.map(function (r) {
              return '<tr>' + hdr.map(function (_, ci) {
                return '<td>' + esc(r[ci] || '') + '</td>';
              }).join('') + '</tr>';
            }).join('') +
          '</tbody></table></div>' +
          (tbl.length - 1 > maxPreview ? '<div class="muted mt-4" style="font-size:12px">Mostrando las primeras ' + maxPreview + ' filas de ' + (tbl.length - 1) + '.</div>' : '') +
        '</details>';
      }

      if (!st.registros.length) {
        html += '<div class="notice warn mt-12">' + icon('i-info') + '<span>No coincidieron registros activos en Supabase con las claves del documento.</span></div>' + renderPreviewTablaCarta();
        resBox.innerHTML = html;
        $('#carta-limpiar', resBox).addEventListener('click', function () { st.registros = []; st.seleccionados = {}; resBox.hidden = true; resBox.innerHTML = ''; });
        return;
      }

      html +=
        '<div class="toolbar mt-12">' +
          '<div><label class="label">Fecha de carga (para cerrar)</label><div class="date" id="carta-fc"></div></div>' +
          '<div><label class="label" for="carta-tk">ID Ticket (opcional)</label><input id="carta-tk" class="field mono" placeholder="Asignar ticket" style="max-width:170px" /></div>' +
          '<span class="spacer"></span>' +
          '<button type="button" class="btn-primary" id="carta-cerrar"' + (marcados.length ? '' : ' disabled') + '>' + icon('i-check') + 'Marcar ' + marcados.length + ' como cerrados</button>' +
        '</div>' +
        '<div class="table-wrap mt-12" style="max-height:420px;overflow:auto"><table class="grid"><thead><tr>' +
          '<th style="width:40px;text-align:center"><input type="checkbox" id="carta-all" title="Marcar pendientes visibles"' + (todosMarcados ? ' checked' : '') + ' /></th>' +
          '<th>ID Ticket</th><th>NUR</th><th>CPT</th><th>Descripción</th>' +
          (st.biMap ? '<th>CPT Callmed (BI)</th><th>Descripción Proveedor (BI)</th><th>Subtotal (BI)</th>' : '') +
          '<th>Proveedor</th><th>Contrarrecibo</th><th>F. Solicitud</th><th>Estatus</th>' +
        '</tr></thead><tbody>' +
        visibles.map(function (r) {
          var cerrado = r.estatus === ESTATUS.CARG;
          var chk = '<input type="checkbox" data-carta-chk="' + r.id + '"' + (st.seleccionados[r.id] ? ' checked' : '') + ' />';
          var bi = st.biMap ? st.biMap[norm(r.cpt)] : null;
          var biCols = st.biMap
            ? (bi
              ? '<td class="mono">' + esc(bi.cod_callmed) + '</td><td>' + esc(bi.desc_prov || '—') + '</td><td class="num">' + formatoMonedaBI(bi.subtotal) + '</td>'
              : '<td colspan="3" class="muted">No encontrado en BI</td>')
            : '';
          return '<tr class="' + (st.seleccionados[r.id] ? 'is-selected' : '') + '">' +
            '<td style="text-align:center">' + chk + '</td>' +
            '<td class="mono">' + esc(r.id_ticket || '—') + '</td>' +
            '<td class="mono">' + esc(r.nur) + '</td>' +
            '<td class="mono">' + esc(r.cpt) + '</td>' +
            '<td>' + esc(r.descripcion) + '</td>' +
            biCols +
            '<td>' + esc(r.proveedor) + '</td>' +
            '<td class="mono">' + esc(r.contrarrecibo || '—') + '</td>' +
            '<td class="num">' + isoADMY(r.fecha_solicitud) + '</td>' +
            '<td>' + badgeEstatus(r.estatus) + (cerrado && r.fecha_carga ? ' <span class="muted" style="font-size:11.5px">' + isoADMY(r.fecha_carga) + '</span>' : '') + '</td>' +
          '</tr>';
        }).join('') +
        '</tbody></table></div>' +
        renderPreviewTablaCarta();

      var oldW = $('.table-wrap', resBox), sTop = oldW ? oldW.scrollTop : 0;
      resBox.innerHTML = html;
      var newW = $('.table-wrap', resBox); if (newW) newW.scrollTop = sTop;

      var fCarga = DateInput($('#carta-fc', resBox), { value: hoyISO() });
      $('#carta-limpiar', resBox).addEventListener('click', function () { st.registros = []; st.seleccionados = {}; resBox.hidden = true; resBox.innerHTML = ''; });
      var chkAll = $('#carta-all', resBox);
      if (chkAll) chkAll.addEventListener('change', function () {
        pendientesVis.forEach(function (r) { if (chkAll.checked) st.seleccionados[r.id] = true; else delete st.seleccionados[r.id]; });
        pintarCarta();
      });
      $$('[data-carta-chk]', resBox).forEach(function (c) {
        c.addEventListener('change', function () {
          var id = +c.dataset.cartaChk;
          if (c.checked) st.seleccionados[id] = true; else delete st.seleccionados[id];
          pintarCarta();
        });
      });
      $('#carta-cerrar', resBox).addEventListener('click', async function () {
        if (!marcados.length || st.guardando) return;
        var fc = fCarga.get();
        if (!fc || fc === 'invalid') { toast('bad', 'Fecha de carga inválida', 'Usa dd/mm/aaaa.'); return; }
        var tkVal = limpiar($('#carta-tk', resBox).value).toUpperCase();
        var ok = await confirmar(
          '¿Marcar ' + marcados.length + (marcados.length === 1 ? ' agregado' : ' agregados') + ' como cerrados?',
          '<p class="card-hint">Se actualizará la fecha de carga a <b>' + isoADMY(fc) + '</b> y el estatus a <b>CARGADO</b>' + (tkVal ? ' con ID Ticket <b>' + esc(tkVal) + '</b>' : '') + '.</p>',
          'Marcar como cerrados'
        );
        if (!ok) return;
        st.guardando = true;
        var btn = $('#carta-cerrar', resBox);
        cargando(btn, true, 'Guardando…');
        try {
          var ids = marcados.map(function (r) { return r.id; });
          var upd = { fecha_carga: fc, estatus: ESTATUS.CARG };
          if (tkVal) upd.id_ticket = tkVal;
          var r = await sb.from('agregados').update(upd).in('id', ids).select('id');
          if (r.error) throw r.error;
          marcados.forEach(function (x) {
            x.fecha_carga = fc; x.estatus = ESTATUS.CARG;
            if (tkVal) x.id_ticket = tkVal;
            delete st.seleccionados[x.id];
          });
          state.consultaSucia = true;
          actualizarContadorNav();
          toast('ok', 'Agregados cerrados', ids.length + (ids.length === 1 ? ' registro actualizado' : ' registros actualizados'));
          pintarCarta();
        } catch (err) {
          toast('bad', 'No se pudo actualizar', mensajeError(err));
          cargando(btn, false);
        } finally {
          st.guardando = false;
        }
      });
    }
  }

  /* =========================================================================
     10. NAVEGACIÓN Y ARRANQUE
     ========================================================================= */
  var VISTAS = ['consulta', 'nuevo', 'actualizar', 'catalogos', 'correos', 'proveedores'];
  // Navegación por #consulta, #nuevo, #actualizar, #catalogos, #correos, #proveedores, respetando el tipo de usuario.
  function enrutar() {
    if ($('#app').hidden) return;
    var v = (location.hash || '').replace('#', '');
    if (v === 'carta') v = 'actualizar';
    if (VISTAS.indexOf(v) < 0) v = state.vista ? 'proveedores' : 'consulta';
    if (state.vista && v !== 'proveedores' && v !== 'actualizar') v = 'proveedores';
    if (v === 'correos' && !state.admin) v = 'consulta';
    if (location.hash !== '#' + v) history.replaceState(null, '', '#' + v);
    cerrarPop();
    $$('.view').forEach(function (s) { s.hidden = s.dataset.view !== v; });
    $$('.nav .tab').forEach(function (t) { if (t.dataset.view === v) t.setAttribute('aria-current', 'page'); else t.removeAttribute('aria-current'); });
    if (v === 'consulta') {
      if (!state.iniciado.consulta) { state.iniciado.consulta = true; iniciarConsulta(); recargar(); }
      else if (state.consultaSucia) recargar();
    } else if (v === 'nuevo') {
      if (!state.iniciado.nuevo) { state.iniciado.nuevo = true; iniciarNuevo(); }
      setTimeout(function () { var b = $('#form-nuevo .combo-btn'); if (b) b.focus(); }, 30);
    } else if (v === 'actualizar') {
      if (!state.iniciado.actualizar) { state.iniciado.actualizar = true; iniciarActualizar(); }
    } else if (v === 'catalogos') {
      if (!state.iniciado.catalogos) { state.iniciado.catalogos = true; iniciarCatalogos(); }
    } else if (v === 'correos') {
      if (!state.iniciado.correos) { state.iniciado.correos = true; iniciarCorreos(); }
      cargarDestinatarios(); actualizarContadorNav();
    } else if (v === 'proveedores') {
      if (!state.iniciado.proveedores) { state.iniciado.proveedores = true; iniciarProveedores(); }
      cargarListaProveedores();
    }
    document.title = { consulta: 'Consulta', nuevo: 'Nuevo agregado', actualizar: 'Actualizar agregado', catalogos: 'Catálogos', correos: 'Correos y respaldo', proveedores: 'Pendientes por proveedor' }[v] + ' · Seguimiento de Agregados';
  }

  // Botón de modo claro / oscuro (se recuerda en el navegador).
  function iniciarTema() {
    var b = $('#theme-toggle');
    function pintar() {
      var oscuro = document.documentElement.getAttribute('data-theme') === 'dark';
      b.innerHTML = icon(oscuro ? 'i-sun' : 'i-moon');
      b.setAttribute('aria-label', oscuro ? 'Cambiar a modo claro' : 'Cambiar a modo oscuro');
    }
    b.addEventListener('click', function () {
      var t = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
      document.documentElement.setAttribute('data-theme', t);
      document.documentElement.classList.toggle('dark', t === 'dark');
      try { localStorage.setItem('agr-theme', t); } catch (e) {}
      pintar();
    });
    pintar();
  }

  // Punto de arranque: creo la conexión a Supabase con los datos de config.js y reviso si hay sesión abierta.
  async function arrancar() {
    iniciarTema();
    if (!configurado()) { mostrar('setup'); return; }
    sb = window.supabase.createClient(CFG.SUPABASE_URL, CFG.SUPABASE_ANON_KEY, {
      auth: { persistSession: true, autoRefreshToken: true, storageKey: 'agr-auth' }
    });
    iniciarSesionUI();
    window.addEventListener('hashchange', enrutar);
    var s = await sb.auth.getSession();
    if (s.data && s.data.session) await alEntrar(s.data.session);
    else { mostrar('login'); $('#login-email').focus(); }
    sb.auth.onAuthStateChange(function (evento, session) {
      if (evento === 'SIGNED_IN' && session && (!state.user || state.user.id !== session.user.id)) alEntrar(session);
      if (evento === 'SIGNED_OUT') {
        state.user = null; cerrarDialogos(); mostrar('login');
        $('#login-pass').value = ''; $('#login-email').focus();
      }
    });
    // Refresca indicadores cuando vuelves a la pestaña (los días avanzan solos)
    document.addEventListener('visibilitychange', function () {
      if (!document.hidden && state.user && state.iniciado.consulta && !$('#view-consulta').hidden) recargar();
    });
  }

  arrancar();
})();
