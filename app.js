// Prioriza la memoria local solo si tiene registros; si está vacía, carga catalogo.js
const cacheLocal = JSON.parse(localStorage.getItem('bodega_catalogo'));
let catalogoMaestro = (Array.isArray(cacheLocal) && cacheLocal.length > 0)
  ? cacheLocal
  : (typeof BASE_DATOS_PRECARGADA !== 'undefined' ? BASE_DATOS_PRECARGADA : []);

let listaAlistamiento = JSON.parse(localStorage.getItem('bodega_alistamiento')) || [];
let indiceActivo = null;
let modoSuma = false;
let ordenActual = { columna: null, ascendente: true };

const scanInput = document.getElementById('scanInput');
const topQtyInput = document.getElementById('topQtyInput');
const topNameInput = document.getElementById('topNameInput');
const qtyLabel = document.getElementById('qtyLabel');
const feedback = document.getElementById('feedback');

function actualizarContadores() {
  document.getElementById('catCount').innerText = catalogoMaestro.length;
  const completados = listaAlistamiento.filter(i => i.completado).length;
  document.getElementById('counter').innerText = `${completados}/${listaAlistamiento.length}`;
}

function guardarEstado() {
  localStorage.setItem('bodega_alistamiento', JSON.stringify(listaAlistamiento));
  actualizarContadores();
}

// Convierte números grandes o en notación científica (7.702E+12) a cadena entera completa
function expandirNumeroCompleto(val) {
  if (val === undefined || val === null) return '';
  let str = String(val).replace(/[\s\r\n\t]/g, '').toUpperCase();
  if (str === '') return '';

  if (/^[0-9]+([.,][0-9]+)?E\+[0-9]+$/.test(str)) {
    const num = Number(str.replace(',', '.'));
    if (!isNaN(num)) {
      return num.toLocaleString('fullwide', { useGrouping: false });
    }
  }
  return str;
}

function normalizarCodigo(val) {
  return expandirNumeroCompleto(val);
}

function renderTable() {
  const tbody = document.getElementById('tableBody');
  tbody.innerHTML = '';

  listaAlistamiento.forEach((item, index) => {
    const tr = document.createElement('tr');
    tr.id = `row-${index}`;

    if (item.completado) {
      const cantAlistada = Number(item.alistados) || 0;
      const cantSolicitada = Number(item.solicitados) || 0;

      if (cantAlistada < cantSolicitada) {
        tr.classList.add('parcial');
      } else {
        tr.classList.add('alistado');
      }
    }

    if (indiceActivo === index) tr.classList.add('active-row');

    tr.innerHTML = `
      <td class="col-del">
        <button class="btn-x" onclick="borrarItem(${index})" ${!item.completado ? 'disabled' : ''} title="Borrar cantidad">X</button>
      </td>
      <td class="col-num">${index + 1}</td>
      <td class="col-ubic" onclick="seleccionarFila(${index}, false)">${item.ubicacion}</td>
      <td class="col-name" onclick="seleccionarFila(${index}, false)">
        <div class="prod-title"><strong>${item.nombre}</strong></div>
        <span class="meta-tag">${item.gama} | Stock: ${item.existencias}</span>
      </td>
      <td class="col-qty" onclick="seleccionarFila(${index}, false)">
        <div class="qty-value">${item.completado ? item.alistados : '-'}</div>
        <span class="meta-tag">de ${item.solicitados}</span>
      </td>
    `;
    tbody.appendChild(tr);
  });
  actualizarContadores();
}

// ORDENAMIENTO DE COLUMNAS (#, Ubic., Nombre, C.)
function ordenarTabla(columna) {
  if (!listaAlistamiento || listaAlistamiento.length === 0) return;

  const itemActivoRef = indiceActivo !== null ? listaAlistamiento[indiceActivo] : null;

  if (columna === 'original') {
    ordenActual = { columna: null, ascendente: true };
    listaAlistamiento.sort((a, b) => (a.ordenOriginal ?? 0) - (b.ordenOriginal ?? 0));
  } else {
    if (ordenActual.columna === columna) {
      ordenActual.ascendente = !ordenActual.ascendente;
    } else {
      ordenActual.columna = columna;
      ordenActual.ascendente = (columna !== 'solicitados');
    }

    const dir = ordenActual.ascendente ? 1 : -1;

    listaAlistamiento.sort((a, b) => {
      if (columna === 'solicitados') {
        return ((Number(a.solicitados) || 0) - (Number(b.solicitados) || 0)) * dir;
      }
      const valA = String(a[columna] || '').trim();
      const valB = String(b[columna] || '').trim();
      return valA.localeCompare(valB, 'es', { numeric: true, sensitivity: 'base' }) * dir;
    });
  }

  if (itemActivoRef) {
    indiceActivo = listaAlistamiento.indexOf(itemActivoRef);
  }

  actualizarIndicadoresOrden();
  guardarEstado();
  renderTable();
}

function actualizarIndicadoresOrden() {
  ['ubicacion', 'nombre', 'solicitados'].forEach(col => {
    const span = document.getElementById(`sort-${col}`);
    if (!span) return;
    span.textContent = (ordenActual.columna === col) ? (ordenActual.ascendente ? '▲' : '▼') : '';
  });
}

function construirDatosExportacion() {
  return listaAlistamiento.map((i, idx) => ({
    '#': idx + 1,
    'Ubicacion': i.ubicacion,
    'Codigo': i.gama,
    'Nombre': i.nombre,
    'Existencias': i.existencias,
    'Solicitados': i.solicitados,
    'Alistados': i.alistados === "" ? 0 : i.alistados,
    'Estado': i.completado ? (Number(i.alistados) < Number(i.solicitados) ? 'PARCIAL' : 'ALISTADO') : 'PENDIENTE'
  }));
}

// Botón 1: Descarga tradicional en Excel (.xlsx)
function exportarResultado() {
  if (listaAlistamiento.length === 0) {
    mostrarMensaje('No hay datos para exportar', 'error');
    return;
  }
  const ws = XLSX.utils.json_to_sheet(construirDatosExportacion());
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Alistamiento");

  const nombreArchivo = `Alistamiento_${new Date().toISOString().slice(0, 10)}.xlsx`;
  const base64Excel = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
  const enlace = document.createElement('a');
  enlace.href = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,' + base64Excel;
  enlace.download = nombreArchivo;
  document.body.appendChild(enlace);
  enlace.click();
  document.body.removeChild(enlace);
  mostrarMensaje('Excel descargado correctamente', 'ok');
}

async function compartirPorCorreo() {
  if (listaAlistamiento.length === 0) {
    mostrarMensaje('No hay datos para enviar', 'error');
    return;
  }

  const fecha = new Date().toISOString().slice(0, 10);
  const nombreExcel = `Alistamiento_${fecha}.xlsx`;
  const datos = construirDatosExportacion();
  const ws = XLSX.utils.json_to_sheet(datos);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Alistamiento");

  const completados = listaAlistamiento.filter(i => i.completado).length;
  const textoResumen = `Reporte de alistamiento (${fecha}) - Completados: ${completados}/${listaAlistamiento.length}`;

  // 1. Verificar si Android permite adjuntar .csv o .txt en este navegador
  const csvTexto = "\uFEFF" + XLSX.utils.sheet_to_csv(ws, { FS: ';' });
  const fileCsv = new File([csvTexto], `Alistamiento_${fecha}.csv`, { type: 'text/csv' });
  const fileTxt = new File([csvTexto], `Alistamiento_${fecha}.txt`, { type: 'text/plain' });

  if (navigator.canShare && navigator.canShare({ files: [fileCsv] })) {
    try {
      await navigator.share({ title: `Alistamiento ${fecha}`, text: textoResumen, files: [fileCsv] });
      return;
    } catch (e) {
      if (e.name === 'AbortError') return;
    }
  } else if (navigator.canShare && navigator.canShare({ files: [fileTxt] })) {
    // Android siempre permite .txt (al abrirlo en PC o cambiar extensión a .csv abre directo en Excel)
    try {
      await navigator.share({ title: `Alistamiento ${fecha}`, text: textoResumen, files: [fileTxt] });
      return;
    } catch (e) {
      if (e.name === 'AbortError') return;
    }
  }

  // 2. Si el celular bloquea adjuntos desde web: descarga el .xlsx real y abre el correo al instante
  const base64Excel = XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
  const enlace = document.createElement('a');
  enlace.href = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,' + base64Excel;
  enlace.download = nombreExcel;
  document.body.appendChild(enlace);
  enlace.click();
  document.body.removeChild(enlace);

  mostrarMensaje(`Descargado ${nombreExcel}. Adjúntalo en el correo`, 'ok');

  const asunto = encodeURIComponent(`Alistamiento Finalizado - ${fecha}`);
  const cuerpo = encodeURIComponent(`${textoResumen}\n\nNota: Adjuntar el archivo "${nombreExcel}" desde la carpeta Descargas.`);
  window.open(`mailto:?subject=${asunto}&body=${cuerpo}`, '_self');
}
function mostrarMensaje(texto, tipo) {
  feedback.innerText = texto;
  feedback.className = `status-msg msg-${tipo}`;
  feedback.style.display = 'block';
  if (navigator.vibrate && tipo === 'error') navigator.vibrate([200, 100, 200]);
  setTimeout(() => { feedback.style.display = 'none'; }, 3500);
}

// Busca el código en la base de datos maestra y devuelve el objeto completo o null
function buscarEnBaseDatos(codigoEscaneado) {
  const clean = normalizarCodigo(codigoEscaneado);
  const sinCeros = clean.replace(/^0+/, '');

  return catalogoMaestro.find(p => {
    const g = normalizarCodigo(p.gama);
    const e = normalizarCodigo(p.ean);
    const c = normalizarCodigo(p.caja);
    return (
      g === clean ||
      (e !== '' && (e === clean || e.replace(/^0+/, '') === sinCeros)) ||
      (c !== '' && (c === clean || c.replace(/^0+/, '') === sinCeros))
    );
  }) || null;
}

function seleccionarFila(index, sumar = false) {
  indiceActivo = index;
  modoSuma = sumar;
  const item = listaAlistamiento[index];

  if (sumar && item.completado) {
    qtyLabel.innerText = `+ C. (${item.alistados})`;
    topNameInput.value = `[SUMAR A ${item.alistados}] ${item.nombre}`;
    topQtyInput.value = '';
  } else {
    qtyLabel.innerText = 'C.';
    topNameInput.value = `[${item.ubicacion}] ${item.nombre} (Solic: ${item.solicitados})`;
    topQtyInput.value = item.completado ? item.alistados : '';
  }

  topQtyInput.disabled = false;
  renderTable();

  const row = document.getElementById(`row-${index}`);
  if (row) row.scrollIntoView({ behavior: 'smooth', block: 'center' });

  topQtyInput.focus();
  topQtyInput.select();
}

function abrirModalNoEncontrado(mensaje) {
  document.getElementById('notFoundText').innerText = mensaje;
  document.getElementById('notFoundModal').style.display = 'flex';
  if (navigator.vibrate) navigator.vibrate([400, 150, 400]);
  setTimeout(() => document.getElementById('btnCloseNotFound').focus(), 100);
}

function cerrarModalNoEncontrado() {
  document.getElementById('notFoundModal').style.display = 'none';
  scanInput.value = '';
  scanInput.focus();
}

// Procesa el código escaneado validando primero contra la base de datos
function procesarCodigoEscaneado(rawCode) {
  const cleanInput = normalizarCodigo(rawCode);
  if (!cleanInput) return;

  const registroBase = buscarEnBaseDatos(cleanInput);
  const codigoGama = registroBase ? normalizarCodigo(registroBase.gama) : cleanInput;
  const index = listaAlistamiento.findIndex(i => normalizarCodigo(i.gama) === codigoGama);

  // 1. Si no existe en la base de datos ni en la lista actual -> Alerta roja
  if (!registroBase && index === -1) {
    mostrarMensaje(`Error: Código ${cleanInput} no existe en la base de datos`, 'error');
    abrirModalNoEncontrado(`El código ingresado:\n"${cleanInput}"\n\nNO está registrado en la base de datos de productos.`);
    return;
  }

  // 2. Si existe en la base de datos pero no está pedido en el alistamiento del día
  if (registroBase && index === -1) {
    mostrarMensaje(`Aviso: ${codigoGama} existe en base, pero no está en este alistamiento`, 'error');
    abrirModalNoEncontrado(`Código reconocido como: ${codigoGama}\n\nEste producto NO está solicitado en la lista de alistamiento actual.`);
    return;
  }

  const item = listaAlistamiento[index];

  if (item.completado) {
    indiceActivo = index;
    document.getElementById('dupText').innerText = `${item.nombre}\n(${item.gama})\nYa tiene ${item.alistados} unidades ingresadas.\n\nPresiona continuar para SUMAR más unidades.`;
    document.getElementById('dupModal').style.display = 'flex';
    if (navigator.vibrate) navigator.vibrate([300, 100, 300]);
    setTimeout(() => document.getElementById('btnConfirmDup').focus(), 100);
  } else {
    seleccionarFila(index, false);
  }
}

// 1. Escaneo en el campo superior "Código"
scanInput.addEventListener('keydown', function(e) {
  if (e.key === 'Enter') {
    e.preventDefault();
    const rawCode = this.value;
    this.value = '';
    procesarCodigoEscaneado(rawCode);
  }
});

// 2. Confirmar cantidad en el campo superior "C." con Enter
topQtyInput.addEventListener('keydown', function(e) {
  if (e.key === 'Enter') {
    e.preventDefault();
    const rawVal = this.value.trim();

    if (rawVal !== '' && (Number(rawVal) > 9999 || rawVal.length > 4)) {
      this.value = '';
      this.disabled = true;
      topNameInput.value = '';
      qtyLabel.innerText = 'C.';
      indiceActivo = null;
      modoSuma = false;
      renderTable();

      scanInput.focus();
      procesarCodigoEscaneado(rawVal);
      return;
    }

    if (indiceActivo === null) return;

    if (rawVal !== '' && Number(rawVal) >= 0) {
      const cantidadIngresada = Number(rawVal);
      const previa = Number(listaAlistamiento[indiceActivo].alistados) || 0;

      if (modoSuma && listaAlistamiento[indiceActivo].completado) {
        listaAlistamiento[indiceActivo].alistados = previa + cantidadIngresada;
        mostrarMensaje(`Sumado: ${previa} + ${cantidadIngresada} = ${listaAlistamiento[indiceActivo].alistados} (${listaAlistamiento[indiceActivo].nombre})`, 'ok');
      } else {
        listaAlistamiento[indiceActivo].alistados = cantidadIngresada;
        mostrarMensaje(`Guardado: ${listaAlistamiento[indiceActivo].nombre} (${cantidadIngresada})`, 'ok');
      }
      listaAlistamiento[indiceActivo].completado = true;
    }

    this.value = '';
    this.disabled = true;
    topNameInput.value = '';
    qtyLabel.innerText = 'C.';
    indiceActivo = null;
    modoSuma = false;

    guardarEstado();
    renderTable();
    scanInput.focus();
  }
});

// Botón X de cada fila con ventana de confirmación
function borrarItem(index) {
  const item = listaAlistamiento[index];
  const confirmar = confirm(`¿Estás seguro de eliminar las ${item.alistados} unidades ingresadas de:\n\n"${item.nombre}" (${item.gama})?`);
  if (!confirmar) return;

  listaAlistamiento[index].alistados = '';
  listaAlistamiento[index].completado = false;
  if (indiceActivo === index) {
    topQtyInput.value = '';
    topQtyInput.disabled = true;
    topNameInput.value = '';
    qtyLabel.innerText = 'C.';
    indiceActivo = null;
    modoSuma = false;
  }
  guardarEstado();
  renderTable();
  mostrarMensaje(`Eliminado: ${item.nombre}`, 'error');
  scanInput.focus();
}

function cerrarModalDuplicado() {
  document.getElementById('dupModal').style.display = 'none';
  if (indiceActivo !== null) {
    seleccionarFila(indiceActivo, true);
  }
}

// VISOR DE BASE DE DATOS
function abrirVisorBase() {
  document.getElementById('dbSearchInput').value = '';
  filtrarBaseDatos();
  document.getElementById('dbModal').style.display = 'flex';
}

function cerrarVisorBase() {
  document.getElementById('dbModal').style.display = 'none';
  scanInput.focus();
}

function filtrarBaseDatos() {
  const filtro = normalizarCodigo(document.getElementById('dbSearchInput').value);
  const tbody = document.getElementById('dbTableBody');
  tbody.innerHTML = '';

  const filtrados = catalogoMaestro.filter(item =>
    normalizarCodigo(item.gama).includes(filtro) ||
    normalizarCodigo(item.ean).includes(filtro) ||
    normalizarCodigo(item.caja).includes(filtro)
  );

  document.getElementById('dbModalCount').innerText = `${filtrados.length} de ${catalogoMaestro.length}`;

  if (filtrados.length === 0) {
    tbody.innerHTML = `<tr><td colspan="3" class="db-empty-cell">No hay códigos cargados o sin coincidencias</td></tr>`;
    return;
  }

  filtrados.slice(0, 200).forEach(item => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td><strong class="db-gama-code">${normalizarCodigo(item.gama)}</strong></td>
      <td>${normalizarCodigo(item.ean) || '-'}</td>
      <td>${normalizarCodigo(item.caja) || '-'}</td>
    `;
    tbody.appendChild(tr);
  });
}

function exportarBaseJS() {
  if (catalogoMaestro.length === 0) {
    alert('Primero sube el Excel en "Subir Base"');
    return;
  }
  const contenido = `const BASE_DATOS_PRECARGADA = ${JSON.stringify(catalogoMaestro, null, 2)};`;
  const blob = new Blob([contenido], { type: 'application/javascript' });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = 'catalogo.js';
  link.click();
}

// Lectura directa del valor binario/numérico exacto (cell.v)
function extraerFilasValidas(sheet) {
  if (!sheet['!ref']) return [];
  const range = XLSX.utils.decode_range(sheet['!ref']);
  const rows = [];

  for (let R = range.s.r; R <= range.e.r; ++R) {
    const row = [];
    let tieneDatos = false;
    for (let C = range.s.c; C <= range.e.c; ++C) {
      const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
      const cell = sheet[cellAddress];
      let val = '';
      if (cell) {
        if (cell.t === 'n' && typeof cell.v === 'number') {
          val = cell.v.toLocaleString('fullwide', { useGrouping: false });
        } else {
          val = expandirNumeroCompleto(cell.v !== undefined ? cell.v : cell.w);
        }
      }
      val = val.trim();
      if (val !== '') tieneDatos = true;
      row.push(val);
    }
    if (tieneDatos) rows.push(row);
  }
  return rows;
}

document.getElementById('excelAlistamiento').addEventListener('change', function(e) {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = function(evt) {
    const data = new Uint8Array(evt.target.result);
    const workbook = XLSX.read(data, { type: 'array', raw: true });
    const rows = extraerFilasValidas(workbook.Sheets[workbook.SheetNames[0]]);
    const datos = rows.slice(1).filter(r => normalizarCodigo(r[1]) !== "");

    if (datos.length === 0 || datos[0].length < 5) {
      mostrarMensaje('Error: El archivo debe tener 5 columnas', 'error');
      e.target.value = '';
      return;
    }

    listaAlistamiento = datos.map((r, idx) => ({
      ordenOriginal: idx,
      ubicacion: String(r[0]).trim(),
      gama: normalizarCodigo(r[1]),
      nombre: String(r[2]).trim(),
      existencias: String(r[3]).trim() || "0",
      solicitados: String(r[4]).trim() || "0",
      alistados: "",
      completado: false
    }));

    ordenActual = { columna: null, ascendente: true };
    actualizarIndicadoresOrden();
    indiceActivo = null;
    modoSuma = false;
    topNameInput.value = '';
    topQtyInput.value = '';
    topQtyInput.disabled = true;
    qtyLabel.innerText = 'C.';
    guardarEstado();
    renderTable();
    mostrarMensaje(`Cargados ${listaAlistamiento.length} ítems`, 'ok');
    scanInput.focus();
    e.target.value = '';
  };
  reader.readAsArrayBuffer(file);
});

document.getElementById('excelCatalogo').addEventListener('change', function(e) {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = function(evt) {
    const data = new Uint8Array(evt.target.result);
    const workbook = XLSX.read(data, { type: 'array', raw: true });
    const rows = extraerFilasValidas(workbook.Sheets[workbook.SheetNames[0]]);

    catalogoMaestro = rows.slice(1)
      .filter(r => normalizarCodigo(r[0]) !== "")
      .map(r => ({
        gama: normalizarCodigo(r[0]),
        ean: normalizarCodigo(r[1]),
        caja: normalizarCodigo(r[2])
      }));

    localStorage.setItem('bodega_catalogo', JSON.stringify(catalogoMaestro));
    actualizarContadores();
    mostrarMensaje(`Base actualizada: ${catalogoMaestro.length} códigos`, 'ok');
    e.target.value = '';
  };
  reader.readAsArrayBuffer(file);
});

function limpiarLista() {
  if (confirm('¿Borrar toda la lista de alistamiento actual?')) {
    listaAlistamiento = [];
    ordenActual = { columna: null, ascendente: true };
    actualizarIndicadoresOrden();
    indiceActivo = null;
    modoSuma = false;
    topNameInput.value = '';
    topQtyInput.value = '';
    topQtyInput.disabled = true;
    qtyLabel.innerText = 'C.';
    guardarEstado();
    renderTable();
    scanInput.focus();
  }
}

renderTable();
