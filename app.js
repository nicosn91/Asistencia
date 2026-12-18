(function () {
  'use strict';
  var $ = function (id) { return document.getElementById(id); };
  var SEGUNDOS_PANTALLA = 15; // vuelve sola al PIN para que el próximo no use la sesión del anterior
  var MINUTOS_PARTE = 5; // si nadie toca nada en el parte, vuelve sola al PIN
  var ultimaInfo = null;
  var pinActual = null, timerSalir = null, ocupadoAhora = false;

  function leer(k) { try { return localStorage.getItem(k) || ''; } catch (e) { return ''; } }
  function guardar(k, v) { try { localStorage.setItem(k, v); } catch (e) {} }

  // ---------- reloj ----------
  var fmtFecha = new Intl.DateTimeFormat('es-AR', { weekday: 'long', day: 'numeric', month: 'long' });
  function tick() {
    var d = new Date();
    $('hora').textContent = String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
    var f = fmtFecha.format(d); $('fecha').textContent = f.charAt(0).toUpperCase() + f.slice(1);
  }
  tick(); setInterval(tick, 5000);

  // ---------- conexión con la planilla ----------
  function api(accion, extra) {
    var url = leer('asistenciaUrl');
    if (!url) return Promise.reject(new Error('Falta conectar la app con la planilla.'));
    return fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' }, // evita la verificación previa de CORS
      body: JSON.stringify(Object.assign({ accion: accion, clave: leer('asistenciaClave') }, extra))
    }).then(function (r) { return r.json(); }, function () {
      throw new Error('Sin conexión. Revisá internet y probá de nuevo.');
    }).then(function (d) {
      if (!d.ok) throw new Error(String(d.error || 'Error').replace(/^Error: /, ''));
      return d.data;
    });
  }

  // ---------- mensajes ----------
  function mensaje(t, tipo) { $('msg').textContent = t || ''; $('msg').className = 'msg ' + (tipo || ''); }
  function ocupado(si) {
    ocupadoAhora = si;
    ['btnIngreso', 'btnSalida'].forEach(function (id) { $(id).disabled = si; });
  }
  function num(h) { return String(h).replace('.', ','); }

  // ---------- vistas ----------
  function ver(id) {
    ['vistaPin', 'vistaMarcar', 'vistaConexion', 'vistaParte', 'vistaLeer'].forEach(function (v) { $(v).classList.toggle('oculto', v !== id); });
  }

  // ---------- PIN ----------
  function pintarPuntos() {
    var n = $('pin').value.length, html = '';
    for (var i = 0; i < n; i++) html += '<span></span>';
    $('puntos').innerHTML = html;
  }
  function tecla(k) {
    if (ocupadoAhora) return;
    var p = $('pin');
    if (k === 'borrar') p.value = p.value.slice(0, -1);
    else if (k === 'ok') return entrar();
    else if (p.value.length < 10) p.value += k;
    mensaje('');
    pintarPuntos();
  }
  $('teclado').addEventListener('click', function (e) {
    var b = e.target.closest('button');
    if (b) tecla(b.getAttribute('data-k'));
  });
  document.addEventListener('keydown', function (e) {
    if ($('vistaPin').classList.contains('oculto')) return;
    if (/^[0-9]$/.test(e.key)) tecla(e.key);
    else if (e.key === 'Backspace') tecla('borrar');
    else if (e.key === 'Enter') tecla('ok');
  });

  function entrar() {
    var pin = $('pin').value.trim();
    if (!pin) return mensaje('Escribí tu PIN.', 'err');
    ocupadoAhora = true; mensaje('Verificando…');
    api('identificar', { pin: pin }).then(function (r) {
      pinActual = pin; limpiarPin(); mensaje('');
      var p = r.ultimoParte;
      // Si hay un parte sin leer de otro compañero, se muestra primero en grande
      if (!r.adentro && p && !p.leido && p.entrega !== r.nombre) { ultimaInfo = r; abrirLeer(p, r); }
      else mostrar(r);
    }).catch(function (e) {
      ocupadoAhora = false; limpiarPin(); mensaje(e.message, 'err');
    });
  }
  function limpiarPin() { $('pin').value = ''; pintarPuntos(); }

  // ---------- marcar ----------
  function mostrar(r) {
    ver('vistaMarcar');
    if (r.companeros) ultimaInfo = r;
    pintarUltimoParte(r.adentro ? null : (ultimaInfo && ultimaInfo.ultimoParte));
    $('saludo').textContent = 'Hola, ' + r.nombre;
    $('estado').textContent = r.adentro ? 'Estás trabajando desde las ' + r.desde : 'No estás marcado como adentro';
    $('estado').classList.toggle('adentro', !!r.adentro);
    $('mesTitulo').textContent = 'Horas de ' + r.mesTexto;
    $('horasMes').textContent = num(r.horasMes);
    $('diasMes').textContent = r.diasMes + (r.diasMes === 1 ? ' día trabajado' : ' días trabajados');
    var ul = $('tramos'); ul.innerHTML = '';
    (r.tramosHoy.length ? r.tramosHoy : ['Sin registros todavía']).forEach(function (t) {
      var li = document.createElement('li'); li.textContent = t; ul.appendChild(li);
    });
    ocupado(false);
    $('btnIngreso').disabled = r.adentro;
    $('btnSalida').disabled = !r.adentro;
    programarSalida();
  }

  function marcar(tipo) {
    ocupado(true); mensaje('Registrando…'); clearTimeout(timerSalir);
    api('marcar', { pin: pinActual, tipo: tipo }).then(function (r) {
      if (tipo === 'salida') { abrirParte(); mensaje('✓ ' + r.mensaje, 'ok'); return; }
      mostrar(r); mensaje('✓ ' + r.mensaje, 'ok');
    }).catch(function (e) {
      ocupado(false); mensaje(e.message, 'err'); programarSalida();
    });
  }

  function programarSalida(seg) {
    seg = seg || SEGUNDOS_PANTALLA;
    clearTimeout(timerSalir);
    var barra = $('barra');
    barra.style.transition = 'none'; barra.style.transform = 'scaleX(1)';
    void barra.offsetWidth;
    barra.style.transition = 'transform ' + seg + 's linear';
    barra.style.transform = 'scaleX(0)';
    timerSalir = setTimeout(salir, seg * 1000);
  }

  function salir() {
    clearTimeout(timerSalir);
    pinActual = null; ocupadoAhora = false; ultimaInfo = null;
    ver('vistaPin'); limpiarPin();
    setTimeout(function () { if (!$('msg').classList.contains('err')) mensaje(''); }, 2500);
  }

  // ---------- último parte (se muestra al llegar) ----------
  function llenarParte(p, quien, dl, conCaja) {
    quien.textContent = 'De ' + (p.entrega || '—') + (p.recibe ? ' para ' + p.recibe : '') + ' · ' + p.fecha + ' · ' + p.turno;
    dl.innerHTML = '';
    var filas = [['Qué quedó pendiente', p.pendiente], ['Impresiones en marcha', p.impresiones], ['Faltantes y novedades', p.novedades], ['Qué se hizo', p.hizo]];
    if (conCaja) filas.push(['Caja y ventas', p.caja]);
    filas.forEach(function (x) {
        if (!x[1]) return;
        var dt = document.createElement('dt'); dt.textContent = x[0];
        var dd = document.createElement('dd'); dd.textContent = x[1];
        dl.appendChild(dt); dl.appendChild(dd);
      });
  }
  function pintarUltimoParte(p) {
    var box = $('ultimoParte');
    if (!p) { box.classList.add('oculto'); return; }
    llenarParte(p, $('ultimoQuien'), $('ultimoDatos'), true);
    box.classList.remove('oculto');
  }

  // ---------- al llegar: leer el último parte ----------
  var parteALeer = null, infoAlLeer = null;
  function abrirLeer(p, r) {
    clearTimeout(timerSalir);
    parteALeer = p; infoAlLeer = r;
    llenarParte(p, $('leerQuien'), $('leerDatos'), true);
    ver('vistaLeer');
    timerSalir = setTimeout(salir, MINUTOS_PARTE * 60000);
  }
  $('btnLeido').addEventListener('click', function () {
    if (!parteALeer) return salir();
    $('btnLeido').disabled = true; mensaje('Guardando…');
    api('leido', { pin: pinActual, fila: parteALeer.fila }).then(function (r) {
      $('btnLeido').disabled = false; parteALeer = null; mensaje('');
      if (infoAlLeer) { infoAlLeer.ultimoParte.leido = true; mostrar(infoAlLeer); } else salir();
    }).catch(function (e) {
      $('btnLeido').disabled = false; mensaje(e.message, 'err');
    });
  });

  // ---------- parte de turno ----------
  var campos = ['pHizo', 'pPendiente', 'pImpresiones', 'pCaja', 'pNovedades'];
  function abrirParte() {
    clearTimeout(timerSalir);
    var sel = $('pRecibe'); sel.innerHTML = '';
    var opciones = ['(nadie / cierre)'].concat((ultimaInfo && ultimaInfo.companeros) || [], ['Nicolás']);
    opciones.forEach(function (n, i) {
      if (opciones.indexOf(n) !== i) return;
      var o = document.createElement('option'); o.textContent = n; o.value = i === 0 ? '' : n; sel.appendChild(o);
    });
    campos.forEach(function (id) { $(id).value = ''; });
    ocupado(false); ver('vistaParte'); $('pHizo').focus();
    esperarParte();
  }
  function esperarParte() {
    clearTimeout(timerSalir);
    timerSalir = setTimeout(salir, MINUTOS_PARTE * 60000);
  }
  $('vistaParte').addEventListener('input', esperarParte);
  $('btnOmitirParte').addEventListener('click', function () { mensaje(''); salir(); });
  $('btnEnviarParte').addEventListener('click', function () {
    var datos = { recibe: $('pRecibe').value };
    ['hizo', 'pendiente', 'impresiones', 'caja', 'novedades'].forEach(function (k, i) { datos[k] = $(campos[i]).value; });
    if (!datos.hizo.trim() && !datos.pendiente.trim()) return mensaje('Completá al menos qué hiciste o qué quedó pendiente.', 'err');
    $('btnEnviarParte').disabled = true; mensaje('Guardando…');
    api('parte', { pin: pinActual, datos: datos }).then(function (r) {
      $('btnEnviarParte').disabled = false; mensaje('✓ ' + r.mensaje, 'ok'); salir();
    }).catch(function (e) {
      $('btnEnviarParte').disabled = false; mensaje(e.message, 'err'); esperarParte();
    });
  });

  $('btnIngreso').addEventListener('click', function () { marcar('ingreso'); });
  $('btnSalida').addEventListener('click', function () { marcar('salida'); });
  $('btnTerminar').addEventListener('click', function () { mensaje(''); salir(); });

  // ---------- conexión ----------
  function abrirConexion() {
    clearTimeout(timerSalir); pinActual = null;
    $('url').value = leer('asistenciaUrl');
    $('clave').value = leer('asistenciaClave');
    mensaje(''); ver('vistaConexion');
  }
  $('btnConexion').addEventListener('click', abrirConexion);
  $('btnCancelarUrl').addEventListener('click', function () { mensaje(''); ver('vistaPin'); });
  $('btnGuardarUrl').addEventListener('click', function () {
    var u = $('url').value.trim();
    if (!/^https:\/\/script\.google\.com\/macros\/s\/[^/]+\/exec$/.test(u)) {
      return mensaje('La dirección tiene que empezar con https://script.google.com/macros/s/ y terminar en /exec', 'err');
    }
    guardar('asistenciaUrl', u);
    guardar('asistenciaClave', $('clave').value.trim());
    ver('vistaPin'); mensaje('Conectada. Ya se puede marcar.', 'ok');
  });

  // ---------- inicio ----------
  if (!leer('asistenciaUrl')) abrirConexion(); else ver('vistaPin');

  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(function () {});
})();
