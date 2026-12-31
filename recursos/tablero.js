
/* lo genera programas/generar_tablero_calidad_colj.py, no editar a mano */

var D = window.DATOS_COLJ;

/* recibe la lista de bimestres con ordinaria y no cuántos, una localidad se puede saltar uno del medio */
function bimestres(conOrdinaria, cerrados) {
  var h = '<span class="bimestres">';
  for (var i = 1; i <= 6; i++) {
    var clase = conOrdinaria.indexOf(i) >= 0 ? 'si' :
                (i <= cerrados ? 'no' : 'pendiente');
    h += '<i class="' + clase + '" title="' + NOMBRE_BIMESTRE[i] +
         (clase === 'pendiente' ? ', en curso o por venir' : '') + '"></i>';
  }
  return h + '</span>';
}

var NOMBRE_BIMESTRE = {1: 'enero y febrero', 2: 'marzo y abril',
                       3: 'mayo y junio', 4: 'julio y agosto',
                       5: 'septiembre y octubre', 6: 'noviembre y diciembre'};

/* solo se marca pasado el umbral, todas las localidades tienen algún número aquí */
function silencio(dias) {
  if (dias === null) return '<span class="neutro">sin sesiones</span>';
  var texto = dias + (dias === 1 ? ' día' : ' días');
  if (dias > D.resumen.dias_alerta) {
    return '<span class="pastilla mal">' + texto + '</span>';
  }
  return '<span class="neutro">' + texto + '</span>';
}

function franja(id, casillas) {
  var nodo = document.getElementById(id);
  if (!nodo) return;
  nodo.innerHTML = casillas.map(function (c) {
    return '<div class="casilla">' +
      '<span class="rotulo">' + c.rot + '</span>' +
      '<div class="valor">' + c.v + '</div>' +
      '<div class="glosa">' + c.glosa + '</div></div>';
  }).join('');
}

/* --------------------------------------------------------------- portada */

function pintarCorte() {
  var nodo = document.getElementById('corte-aviso');
  if (!nodo) return;
  nodo.innerHTML = 'La fecha de corte es el <b>' + D.corte + '</b>: el día ' +
    'en que sesionó el último COLJ registrado.';
}

function listaAnios(anios) {
  if (anios.length < 2) return String(anios[0]);
  return anios.slice(0, -1).join(', ') + ' y ' + anios[anios.length - 1];
}

function tituloZoom() {
  return D.abierto ? 'Zoom año en curso' : 'Zoom ' + D.anio;
}

function pintarCampos() {
  var r = D.resumen;
  var campos = [
    {href: 'html/estadisticas.html', num: '1', titulo: 'Estadísticas generales',
     glosa: 'Las sesiones de ' + listaAnios(D.anios_serie) +
            ' en las veinte localidades.'},
    {href: 'html/zoom.html', num: '2', titulo: tituloZoom(),
     glosa: 'Cómo va cada localidad en ' + D.anio + '.'},
    {href: 'html/enlaces.html', num: '3',
     titulo: 'Enlaces generales para el análisis de los COLJ', glosa: ''}
  ];
  var nodo = document.getElementById('campos');
  if (!nodo) return;
  nodo.innerHTML = campos.map(function (c) {
    return '<a class="campo" href="' + c.href + '">' +
      '<div class="titulo-campo"><span class="num">' + c.num + '.</span>' +
      c.titulo + '</div>' +
      (c.glosa ? '<div class="glosa-campo">' + c.glosa + '</div>' : '') + '</a>';
  }).join('');
}

/* el asterisco marca el año abierto, todavía puede recibir actas */
function pintarFranjaAnios() {
  var t = D.totales_serie;
  var glosas = {2024: 'Año completo, con sesiones mensuales.',
                2025: 'Año completo, ya con sesiones ordinarias bimensuales.'};
  franja('franja-anios', D.anios_serie.map(function (a) {
    var delTablero = a === D.anio;
    return {
      v: t['a' + a] + (delTablero && D.abierto ? '*' : ''),
      rot: 'Actas ' + a,
      glosa: !delTablero ? (glosas[a] || 'Año completo.') :
        (D.abierto ? 'Año en curso' : 'Año completo') +
        ', con corte al ' + D.corte + '.'
    };
  }));
}

function pintarSerie() {
  var anios = D.anios_serie;
  var celdas = function (fila) {
    return anios.map(function (a) {
      return '<td>' + fila['a' + a] + '</td>';
    }).join('');
  };
  var filas = D.serie.map(function (l) {
    return '<tr><td>' + l.localidad + '</td>' + celdas(l) + '</tr>';
  }).join('');
  document.getElementById('tabla-serie').innerHTML = filas +
    '<tr class="total"><td>Total</td>' + celdas(D.totales_serie) + '</tr>';
}

/* dentro de innerHTML &reg= o &para= se leen como entidades y rompen el enlace sin avisar */
function escaparUrl(u) {
  return String(u).replace(/&/g, '&amp;').replace(/"/g, '%22');
}

function fichaEnlace(e) {
  var cuerpo = '<div class="nombre-enlace">' + e.nombre + '</div>' +
    '<div class="glosa">' + e.glosa + '</div>';
  if (e.url) {
    return '<a class="enlace" href="' + escaparUrl(e.url) + '" target="_blank" ' +
      'rel="noopener">' + cuerpo +
      '<span class="ir">Abrir &rarr;</span></a>';
  }
  return '<div class="enlace">' + cuerpo +
    '<span class="marca-pendiente">Dirección por definir</span></div>';
}

function pintarEnlaces() {
  [['enlaces-publicos', 'publico'], ['enlaces-restringidos', 'restringido']]
    .forEach(function (grupo) {
      var nodo = document.getElementById(grupo[0]);
      if (!nodo) return;
      var fichas = D.enlaces.filter(function (e) {
        return e.acceso === grupo[1];
      });
      nodo.innerHTML = fichas.map(fichaEnlace).join('');
      // un grupo sin enlaces se esconde con su título, para no dejar un rótulo solo
      var rotulo = nodo.previousElementSibling;
      var visible = fichas.length ? '' : 'none';
      nodo.style.display = visible;
      if (rotulo && rotulo.classList.contains('rotulo-seccion')) {
        rotulo.style.display = visible;
      }
    });
}

// cuentan como sesión porque se convocaron y tienen acta, la nota dice que no se hicieron
function sinQuorum(n) {
  if (!n) return '';
  return n === 1 ? ' Una no se realizó por falta de quórum.'
                 : ' De ellas, ' + n + ' no se realizaron por falta de quórum.';
}

function pintarPanorama() {
  var r = D.resumen;
  franja('franja-general', [
    {v: r.sesiones_formulario, rot: 'Sesiones reportadas',
     glosa: r.ordinarias + ' ordinarias y ' + r.extraordinarias +
            ' extraordinarias en las 20 localidades.' + sinQuorum(r.sin_quorum)},
    {v: r.al_dia_sesiones + ' de 20', rot: 'Localidades al día en sesiones',
     glosa: 'Reportaron las ' + r.ordinarias_exigidas +
            ' sesiones ordinarias que se esperan al corte.'}
  ]);
}

/* ------------------------------------------------------- páginas internas */

function pintarPeriodicidad() {
  var filas = D.localidades.map(function (l) {
    return '<tr>' +
      '<td>' + l.localidad + '</td>' +
      '<td>' + bimestres(l.bimestres_con_ordinaria, l.bimestres_exigidos) +
      '</td>' +
      '<td>' + (l.faltan_ordinarias
                ? '<span class="pastilla mal">' + l.ordinarias + ' de ' +
                  l.ordinarias_exigidas + '</span>'
                : '<span class="neutro">' + l.ordinarias + '</span>') +
      '</td>' +
      '<td>' + l.extraordinarias + '</td>' +
      '<td>' + l.sesiones_formulario +
        (l.sin_quorum.length ? '<sup>*</sup>' : '') + '</td>' +
      '<td>' + silencio(l.dias_sin_sesionar) + '</td></tr>';
  }).join('');
  var conNota = D.localidades.filter(function (l) {
    return l.sin_quorum.length;
  });
  document.getElementById('nota-sin-quorum').innerHTML = conNota.length
    ? '* El total incluye sesiones que se convocaron y no se realizaron por ' +
      'falta de quórum, según sus actas (' + conNota.map(function (l) {
        return l.localidad + ', ' + l.sin_quorum.join(' y ');
      }).join('; ') + '). Se cuentan porque se convocaron y tienen acta.'
    : '';
  var r = D.resumen;
  document.getElementById('tabla-periodicidad').innerHTML = filas +
    '<tr class="total"><td>Total</td><td></td>' +
    '<td>' + r.ordinarias + '</td>' +
    '<td>' + r.extraordinarias + '</td>' +
    '<td>' + r.sesiones_formulario + '</td>' +
    '<td></td></tr>';

  // va en la leyenda y no en el total, esa fila solo suma columnas
  var aviso = document.getElementById('resumen-silencio');
  if (aviso) {
    aviso.innerHTML = r.en_silencio
      ? 'Al corte, ' + r.en_silencio + (r.en_silencio === 1 ? ' localidad.' : ' localidades.')
      : 'Al corte, ninguna.';
  }
}

function miles(n) {
  var s = String(n), salida = '';
  while (s.length > 3) {
    salida = '.' + s.slice(-3) + salida;
    s = s.slice(0, -3);
  }
  return s + salida;
}
function mayuscula(t) { return t.charAt(0).toUpperCase() + t.slice(1); }
function enumerar(lista) {
  if (lista.length < 2) return lista.join('');
  return lista.slice(0, -1).join(', ') + ' y ' + lista[lista.length - 1];
}

function pintarConsulta() {
  var selLoc = document.getElementById('filtro-localidad');
  if (!selLoc) return;
  var selDesde = document.getElementById('filtro-desde');
  var selHasta = document.getElementById('filtro-hasta');
  var selTipo = document.getElementById('filtro-tipo');
  var selOrden = document.getElementById('filtro-orden');
  var quitar = document.getElementById('quitar-filtros');
  var tabla = document.getElementById('tabla-consulta');
  var M = D.meses;
  var nombres = M.nombres_consulta;
  // alfabético y no el orden oficial, así se buscan
  var todas = D.localidades.map(function (l) { return l.localidad; })
    .sort(function (a, b) { return a.localeCompare(b, 'es'); });

  selLoc.innerHTML = '<option value="">Todas</option>' +
    todas.map(function (l) { return '<option>' + l + '</option>'; }).join('');
  var opciones = nombres.map(function (n, i) {
    return '<option value="' + (i + 1) + '">' + mayuscula(n) + '</option>';
  }).join('');
  selDesde.innerHTML = opciones;
  selHasta.innerHTML = opciones;
  // el valor es el rótulo que trae la sesión, no el texto de la opción
  selTipo.innerHTML = '<option value="">Todas</option>' +
    '<option value="Ordinaria">Ordinarias</option>' +
    '<option value="Extraordinaria">Extraordinarias</option>';
  // la lista y el clic en los títulos comparten el mismo orden
  // nombres y fechas arrancan de menor a mayor, cifras de mayor a menor
  var COLUMNAS = [
    {id: 'localidad', rot: 'Localidad', asc: 'A a Z', desc: 'Z a A'},
    {id: 'numero', rot: 'Sesión', corto: 'N.º', asc: 'primera a última',
     desc: 'última a primera'},
    {id: 'fecha', rot: 'Fecha', asc: 'más antigua primero',
     desc: 'más reciente primero'},
    {id: 'tipo', rot: 'Tipo', asc: 'ordinarias primero',
     desc: 'extraordinarias primero'},
    {id: 'asistencias', rot: 'Asistentes', corto: 'Asist.', cifra: true,
     asc: 'de menos a más', desc: 'de más a menos'},
    {id: 'jovenes', rot: 'Jóvenes', corto: 'Jóv.', cifra: true,
     asc: 'de menos a más', desc: 'de más a menos'}
  ];
  selOrden.innerHTML = COLUMNAS.map(function (c) {
    var sentidos = c.cifra ? ['desc', 'asc'] : ['asc', 'desc'];
    return sentidos.map(function (s) {
      return '<option value="' + c.id + '-' + s + '">' + c.rot + ' (' + c[s] +
        ')</option>';
    }).join('');
  }).join('');
  function esCifra(id) {
    return COLUMNAS.some(function (c) { return c.id === id && c.cifra; });
  }
  var RANGO_TIPO = {'Ordinaria': 0, 'Extraordinaria': 1};
  var TIPO_CORTO = {'Ordinaria': 'Ord.', 'Extraordinaria': 'Extra.'};
  function conCorto(largo, corto) {
    return corto ? '<span class="largo">' + largo + '</span>' +
      '<span class="corto">' + corto + '</span>' : largo;
  }
  function comparar(id, a, b) {
    if (id === 'localidad') return a.localidad.localeCompare(b.localidad, 'es');
    if (id === 'tipo') return (RANGO_TIPO[a.tipo] === undefined ? 2 : RANGO_TIPO[a.tipo]) -
      (RANGO_TIPO[b.tipo] === undefined ? 2 : RANGO_TIPO[b.tipo]);
    if (id === 'fecha') return (a.mes * 100 + a.dia) - (b.mes * 100 + b.dia);
    return a[id] - b[id];
  }
  // flechas en SVG, el iPhone pinta la flecha doble como emoji
  var TRAZOS_FLECHA = {
    asc: 'M4 11V1.5M1 4.5l3-3 3 3',
    desc: 'M4 1v9.5M1 7.5l3 3 3-3',
    ambas: 'M4 1.5v9M1.5 4l2.5-2.5L6.5 4M1.5 8l2.5 2.5L6.5 8'
  };
  function flechaOrden(sentido) {
    return '<svg class="flecha" viewBox="0 0 8 12" aria-hidden="true">' +
      '<path d="' + TRAZOS_FLECHA[sentido] + '" fill="none"' +
      ' stroke="currentColor" stroke-width="1.5" stroke-linecap="round"' +
      ' stroke-linejoin="round"/></svg>';
  }
  var orden;

  function valoresIniciales() {
    selLoc.value = '';
    selDesde.value = '1';
    selHasta.value = String(nombres.length);
    selTipo.value = '';
    orden = {id: 'localidad', asc: true};
  }

  function actualizar(cambio) {
    var desde = +selDesde.value, hasta = +selHasta.value;
    if (desde > hasta) {
      if (cambio === selHasta) { desde = hasta; selDesde.value = desde; }
      else { hasta = desde; selHasta.value = hasta; }
    }
    var loc = selLoc.value, tipo = selTipo.value;
    var lista = M.sesiones.filter(function (s) {
      return s.mes >= desde && s.mes <= hasta && (!loc || s.localidad === loc) &&
        (!tipo || s.tipo === tipo);
    });
    function deTipo(cuantas) {
      if (!tipo) return '';
      return ' ' + tipo.toLowerCase() + (cuantas === 1 ? '' : 's');
    }

    var tA = 0, tJ = 0, conSesion = {};
    lista.forEach(function (s) {
      tA += s.asistencias; tJ += s.jovenes; conSesion[s.localidad] = true;
    });
    var n = lista.length;
    var periodo = desde === hasta ? 'en ' + nombres[desde - 1]
      : 'de ' + nombres[desde - 1] + ' a ' + nombres[hasta - 1];
    var sesiones = '<b>' + n + (n === 1 ? ' sesión' : ' sesiones') +
      deTipo(n) + '</b>';
    // promedio y no total, el total suma participaciones y se lee como personas distintas
    var pA = n ? Math.round(tA / n) : 0, pJ = n ? Math.round(tJ / n) : 0;
    var deJovenes = pJ ? pJ + (pJ === 1 ? ' de ellos joven.' : ' de ellos jóvenes.')
      : (tJ ? 'menos de uno de ellos joven.' : 'ninguno joven.');
    var cifras = n === 1
      ? ', con ' + tA + ' asistentes, ' + deJovenes
      : ', con un promedio de ' + pA + ' asistentes por sesión, ' + deJovenes;
    var texto;
    if (loc) {
      texto = n ? loc + ' tuvo ' + sesiones + ' ' + periodo + cifras
                : loc + ' no tuvo sesiones' + deTipo(2) + ' ' + periodo + '.';
    } else if (!n) {
      texto = mayuscula(periodo) + ' no hubo sesiones' + deTipo(2) + '.';
    } else {
      var nLoc = Object.keys(conSesion).length;
      var faltan = todas.filter(function (l) { return !conSesion[l]; });
      texto = mayuscula(periodo) + ' hubo ' + sesiones + ' en <b>' + nLoc +
        (nLoc === 1 ? ' localidad' : ' localidades') + '</b>' + cifras +
        '<span class="sin-sesion">' + (faltan.length
          ? 'Sin sesión' + deTipo(1) + ' en ese periodo: ' + enumerar(faltan) + '.'
          : tipo
            ? 'Las ' + todas.length + ' localidades tuvieron sesión' + deTipo(1) +
              ' en ese periodo.'
            : 'Las ' + todas.length + ' localidades sesionaron en ese periodo.') +
        '</span>';
    }
    document.getElementById('resumen-consulta').innerHTML = texto;

    if (cambio === selOrden) {
      var partes = selOrden.value.split('-');
      orden = {id: partes[0], asc: partes[1] === 'asc'};
    }
    selOrden.value = orden.id + '-' + (orden.asc ? 'asc' : 'desc');

    var cambiado = loc || tipo || desde !== 1 || hasta !== nombres.length ||
      orden.id !== 'localidad' || !orden.asc;
    quitar.style.visibility = cambiado ? 'visible' : 'hidden';

    var conLoc = !loc, conTipo = !tipo;
    lista.sort(function (a, b) {
      var d = comparar(orden.id, a, b);
      if (!orden.asc) d = -d;
      return d || comparar('localidad', a, b) || comparar('fecha', a, b);
    });
    var visibles = COLUMNAS.filter(function (c) {
      return (conLoc || c.id !== 'localidad') && (conTipo || c.id !== 'tipo');
    });
    var cab = visibles.map(function (c) {
      var activa = c.id === orden.id;
      var flecha = flechaOrden(activa ? (orden.asc ? 'asc' : 'desc') : 'ambas');
      return '<th' + (activa ? ' aria-sort="' +
          (orden.asc ? 'ascending' : 'descending') + '"' : '') + '>' +
        '<button type="button" class="ordenar' + (activa ? ' activa' : '') +
        '" data-col="' + c.id + '" aria-label="' + c.rot + '">' +
        conCorto(c.rot, c.corto) + flecha + '</button></th>';
    }).join('');
    var filas = lista.map(function (s) {
      return '<tr>' + (conLoc ? '<td>' + s.localidad + '</td>' : '') +
        '<td>' + s.numero + '</td>' +
        '<td class="sin-corte">' + s.dia +
        conCorto(' de ' + nombres[s.mes - 1], ' ' + nombres[s.mes - 1].slice(0, 3)) +
        (s.sin_quorum ? '<sup>*</sup>' : '') + '</td>' +
        (conTipo ? '<td class="sin-corte">' + conCorto(s.tipo, TIPO_CORTO[s.tipo]) +
          '</td>' : '') +
        '<td>' + miles(s.asistencias) + '</td>' +
        '<td>' + miles(s.jovenes) + '</td></tr>';
    }).join('');
    var vacias = new Array(visibles.length - 2).join('<td></td>');
    tabla.className = conLoc ? '' : 'una-localidad';
    tabla.innerHTML = '<thead><tr>' + cab + '</tr></thead><tbody>' + filas +
      '<tr class="total"><td>Promedio</td>' + vacias +
      '<td>' + (n ? pA : '') + '</td>' +
      '<td>' + (n ? pJ : '') + '</td></tr>' +
      '</tbody>';
    tabla.parentNode.style.display = n ? '' : 'none';
    document.getElementById('nota-consulta-quorum').innerHTML =
      lista.some(function (s) { return s.sin_quorum; })
        ? '* Sesión convocada que no se realizó por falta de quórum, según su acta.'
        : '';
  }

  [selLoc, selDesde, selHasta, selTipo, selOrden].forEach(function (s) {
    s.addEventListener('change', function () { actualizar(s); });
  });
  tabla.addEventListener('click', function (e) {
    var boton = e.target.closest('button.ordenar');
    if (!boton) return;
    var id = boton.getAttribute('data-col');
    orden = orden.id === id ? {id: id, asc: !orden.asc}
                            : {id: id, asc: !esCifra(id)};
    actualizar(null);
    // al repintar se pierde el foco, vuelve al título para quien usa teclado
    var nuevo = tabla.querySelector('button[data-col="' + id + '"]');
    if (nuevo) nuevo.focus();
  });
  quitar.addEventListener('click', function () {
    valoresIniciales();
    actualizar(null);
  });
  valoresIniciales();
  actualizar(null);
}

