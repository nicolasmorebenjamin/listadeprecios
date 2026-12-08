const DOCUMENTO_PUBLICADO = 'https://docs.google.com/document/d/e/2PACX-1vRYuEJAWCqb3TKXHiO24XBo3ip9PX4z1EiWissi8ccsM2WUBsueH-KuU3_BX3deaoEk3_XD1dxjX-Wn/pub?embedded=true';
const CLAVE_ID_PLANILLA = 'ID_PLANILLA_PRECIOS';
const CLAVE_FECHA_PRECIOS = 'FECHA_CAMBIO_PRECIOS';
function iniciarSincronizacion() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(CLAVE_ID_PLANILLA);
  if (!id) { const sheet = SpreadsheetApp.create('Precios sincronizados desde Google Docs'); id = sheet.getId(); props.setProperty(CLAVE_ID_PLANILLA, id); }
  sincronizarPrecios();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sincronizarPrecios').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sincronizarPrecios').timeBased().everyMinutes(1).create();
  console.log('Planilla: ' + SpreadsheetApp.openById(id).getUrl());
}
function sincronizarPrecios() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const response = UrlFetchApp.fetch(DOCUMENTO_PUBLICADO + '&_cb=' + Date.now(), {muteHttpExceptions:true,headers:{'Cache-Control':'no-cache'}});
    if (response.getResponseCode() !== 200) throw new Error('Google Docs respondió ' + response.getResponseCode());
    const lista = extraerLista(response.getContentText());
    if (!lista.length) throw new Error('No se encontraron productos en el documento publicado.');
    const id = PropertiesService.getScriptProperties().getProperty(CLAVE_ID_PLANILLA);
    if (!id) throw new Error('Primero ejecutá iniciarSincronizacion().');
    const sheet = SpreadsheetApp.openById(id).getSheets()[0];
    // Solo se cambia la fecha cuando cambió algún precio o se agregó/borró un producto.
    const props = PropertiesService.getScriptProperties();
    if (huellaLista(lista.map(x => [x.nombre, x.precio])) !== huellaLista(leerLista()) || !props.getProperty(CLAVE_FECHA_PRECIOS)) props.setProperty(CLAVE_FECHA_PRECIOS, new Date().toISOString());
    // La planilla se reescribe entera: lo que se borra del doc se borra acá también.
    const rows = [['Producto','Precio','Sección'], ...lista.map(x => [x.nombre, x.precio === null ? '' : x.precio, x.seccion])];
    sheet.clearContents(); sheet.getRange(1,1,rows.length,3).setValues(rows); sheet.setFrozenRows(1); sheet.autoResizeColumns(1,3);
    PropertiesService.getScriptProperties().setProperty('ULTIMA_SINCRONIZACION', new Date().toISOString());
  } finally { lock.releaseLock(); }
}
function doGet(e) {
  const precios = leerPrecios();
  // Fecha del último cambio real de precios (la página la muestra arriba).
  const fecha = PropertiesService.getScriptProperties().getProperty(CLAVE_FECHA_PRECIOS);
  if (fecha) precios._actualizado = fecha;
  // Lista completa en el orden del doc: la página la usa para ocultar lo borrado y mostrar lo nuevo.
  precios._lista = leerLista();
  const json = JSON.stringify(precios); const callback = e && e.parameter && e.parameter.callback;
  if (callback && new RegExp('^[A-Za-z_$][A-Za-z0-9_$]*$').test(callback)) return ContentService.createTextOutput(callback + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
function leerPrecios() {
  const id = PropertiesService.getScriptProperties().getProperty(CLAVE_ID_PLANILLA); if (!id) return {};
  const rows = SpreadsheetApp.openById(id).getSheets()[0].getDataRange().getValues(); const prices = {};
  rows.slice(1).forEach(row => { if (row[0] && row[1] !== '' && Number.isFinite(Number(row[1]))) prices[normalizar(row[0])] = Number(row[1]); });
  return prices;
}
// [[nombre, precio o null si no tiene, sección], ...] tal como está en la planilla.
function leerLista() {
  const id = PropertiesService.getScriptProperties().getProperty(CLAVE_ID_PLANILLA); if (!id) return [];
  const rows = SpreadsheetApp.openById(id).getSheets()[0].getDataRange().getValues();
  return rows.slice(1).filter(row => row[0]).map(row => [String(row[0]), (row[1] === '' || !Number.isFinite(Number(row[1]))) ? null : Number(row[1]), String(row[2] || '')]);
}
// Lee las tablas del doc. Las celdas en MAYÚSCULAS son títulos de sección (JAMONES, VARIOS...);
// cada producto queda con la sección de su columna. Sin precio = null ("Consultar").
function extraerLista(html) {
  const slash = String.fromCharCode(92); const any = '[' + slash + 's' + slash + 'S]*?';
  const lista = []; const vistas = {};
  const tablaRegex = new RegExp('<table[^>]*>(' + any + ')</table>', 'gi'); let tablaMatch;
  while ((tablaMatch = tablaRegex.exec(html)) !== null) {
    const secciones = {};
    const rowRegex = new RegExp('<tr[^>]*>(' + any + ')</tr>', 'gi'); let rowMatch;
    while ((rowMatch = rowRegex.exec(tablaMatch[1])) !== null) {
      const cellRegex = new RegExp('<(?:td|th)[^>]*>(' + any + ')</(?:td|th)>', 'gi'); const cells = []; let cellMatch;
      while ((cellMatch = cellRegex.exec(rowMatch[1])) !== null) cells.push(textoPlano(cellMatch[1]));
      for (let i = 0; i < cells.length; i += 2) {
        const nombre = cells[i]; const valor = cells[i + 1] || '';
        if (!nombre) continue;
        if (esTitulo(nombre)) {
          vistas[nombre] = (vistas[nombre] || 0) + 1;
          secciones[i] = vistas[nombre] > 1 ? nombre + ' (' + vistas[nombre] + ')' : nombre;
          continue;
        }
        const m = valor.match(new RegExp('^' + slash + 's*' + slash + '$' + slash + 's*([0-9.,]+)'));
        const precio = m ? Number(m[1].replace(new RegExp('[^0-9]', 'g'), '')) : null;
        lista.push({ nombre: nombre, precio: Number.isFinite(precio) ? precio : null, seccion: secciones[i] || '' });
      }
    }
  }
  return lista;
}
function esTitulo(texto) {
  return texto === texto.toUpperCase() && texto !== texto.toLowerCase();
}
function huellaLista(pares) {
  return JSON.stringify(pares.map(([nombre, precio]) => [normalizar(nombre), precio]).sort((a, b) => a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0));
}
function textoPlano(html) {
  const slash = String.fromCharCode(92);
  return html.replace(new RegExp('<br' + slash + 's*' + slash + '/?' + '>','gi'),' ').replace(new RegExp('<[^>]*>','g'),' ')
    .replace(new RegExp('&nbsp;','gi'),' ').replace(new RegExp('&amp;','gi'),'&').replace(new RegExp('&lt;','gi'),'<')
    .replace(new RegExp('&gt;','gi'),'>').replace(new RegExp('&quot;','gi'),'"').replace(new RegExp('&#39;|&apos;','gi'),"'")
    .replace(new RegExp('&#([0-9]+);','g'),(_,n)=>String.fromCodePoint(Number(n)))
    .replace(new RegExp('&#x([0-9a-f]+);','gi'),(_,n)=>String.fromCodePoint(parseInt(n,16)))
    .replace(new RegExp(slash + 's+','g'),' ').trim();
}
function normalizar(texto) {
  const slash = String.fromCharCode(92);
  return texto.toLowerCase().normalize('NFD').replace(new RegExp('[' + slash + 'u0300-' + slash + 'u036f]','g'),'').replace(new RegExp(slash + 's+','g'),' ').trim();
}
