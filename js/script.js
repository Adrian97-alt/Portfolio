/* =====================================================================
       UF1842: Datos centralizados de los 4 proyectos reales de Apps Script
       ===================================================================== */
const proyectos = [
  {
    id: "consultora-tareas-email",
    titulo: "Envío de tareas pendientes (Consultora Financiera)",
    categoria: "Gmail",
    etiquetas: ["Sheets", "Gmail", "Filtros"],
    icono: "\u{1F4E4}",
    resumen:
      "Menú personalizado en Google Sheets que pide el nombre de un responsable, filtra visualmente sus tareas no completadas y le envía un correo HTML replicando los colores y estructura de la tabla original.",
    queAprendi: [
      "Crear menús y cuadros de diálogo en Sheets con SpreadsheetApp.getUi() y ui.prompt().",
      "Leer en bloque valores, fondos y colores de texto para conservar el estilo visual en el correo.",
      "Aplicar filtros dinámicos con newFilterCriteria() y forzar su visualización mediante SpreadsheetApp.flush().",
      "Construir una tabla HTML con estilos en línea y enviarla con GmailApp.sendEmail().",
      "Validar entradas vacías y comprobar que exista un correo destino antes de enviar.",
    ],
    requisitos:
      'Hoja llamada "Hoja 1" con encabezados en B8:J8 y datos en B9:J23 (Col D: Responsable, Col E: Email, Col J: Estado). Requiere permisos de Sheets y Gmail.',
    urlRepo:
      "https://docs.google.com/spreadsheets/d/13qg14PI-jtl-j2IKl3bPfkR_v5F2CRaY0ib1OHBj1yo/edit?usp=sharing",
    archivos: [
      {
        nombre: "Hoja de calculo",
        tipo: "iframe",
        url: "https://docs.google.com/spreadsheets/d/e/2PACX-1vRMGYsEWff0tL9cotVZ3H6qGYrkKtFdzuNY8mZ8xqTaymKvItNIWSbRS9bDo_vVM79EExxOjK31yxmF/pubhtml?widget=true&headers=false",
      },
      {
        nombre: "Código.gs",
        codigo: `/**
 * Añade un menú personalizado al abrir la hoja como alternativa rápida al botón.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Gestión Consultora')
    .addItem('Filtrar y Enviar Tareas Pendientes', 'filtrarYEnviarCorreo')
    .addToUi();
}

/**
 * Función principal asignada al botón de la hoja:
 * 1. Pide el nombre del consultor.
 * 2. Filtra visualmente la tabla (por persona y tareas no completadas).
 * 3. Extrae el correo de la columna E ("Email Responsable").
 * 4. Envía un email HTML con la tabla pegada dentro del cuerpo.
 */
function filtrarYEnviarCorreo() {
  const ui = SpreadsheetApp.getUi();
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Hoja 1');

  // 1. Pedir el nombre de la persona
  const respuesta = ui.prompt(
    'Enviar Tareas Pendientes',
    'Escribe el nombre del responsable (ej. Adrián Sánchez):',
    ui.ButtonSet.OK_CANCEL
  );

  if (respuesta.getSelectedButton() !== ui.Button.OK) return;
  const nombreBuscado = respuesta.getResponseText().trim();
  if (!nombreBuscado) {
    ui.alert('Por favor, introduce un nombre válido.');
    return;
  }

  // Rango de la tabla: B8 (encabezados) hasta J23 (última fila)
  const rangoTabla = hoja.getRange('B8:J23');
  const datos = rangoTabla.getValues();
  const fondos = rangoTabla.getBackgrounds();
  const coloresTexto = rangoTabla.getFontColors();

  // 2. Aplicar filtro visual (Col D = 4, Col J = 10)
  if (hoja.getFilter()) {
    hoja.getFilter().remove();
  }
  const filtro = rangoTabla.createFilter();

  const criterioPersona = SpreadsheetApp.newFilterCriteria()
    .whenTextContains(nombreBuscado)
    .build();
  filtro.setColumnFilterCriteria(4, criterioPersona);

  const criterioPendientes = SpreadsheetApp.newFilterCriteria()
    .setHiddenValues(['Completado'])
    .build();
  filtro.setColumnFilterCriteria(10, criterioPendientes);

  SpreadsheetApp.flush();

  // 3. Localizar el correo y construir las filas filtradas
  let emailDestino = '';
  let nombreReal = nombreBuscado;
  const filasFiltradas = [];

  for (let i = 1; i < datos.length; i++) {
    const responsable = datos[i][2].toString();
    const email = datos[i][3].toString().trim();
    const estado = datos[i][8].toString().trim();

    if (responsable.toLowerCase().includes(nombreBuscado.toLowerCase()) && estado !== 'Completado') {
      if (!emailDestino && email) {
        emailDestino = email;
        nombreReal = responsable;
      }
      filasFiltradas.push({
        valores: datos[i],
        fondos: fondos[i],
        colores: coloresTexto[i]
      });
    }
  }

  if (filasFiltradas.length === 0) {
    ui.alert('No se encontraron tareas pendientes para "' + nombreBuscado + '".');
    return;
  }

  if (!emailDestino) {
    ui.alert('Se encontraron tareas, pero la celda de correo está vacía para ' + nombreReal + '.');
    return;
  }

  // 4. Construir la tabla HTML omitiendo la columna E (Email)
  const indicesColumnas = [0, 1, 2, 4, 5, 6, 7, 8];
  let tablaHtml = '<table style="border-collapse: collapse; font-family: Arial, sans-serif; font-size: 13px; width: 100%; border: 1px solid #d0d7de;">';

  tablaHtml += '<thead><tr>';
  indicesColumnas.forEach(colIdx => {
    tablaHtml += \`<th style="background-color: \${fondos[0][colIdx]}; color: \${coloresTexto[0][colIdx]}; padding: 8px 10px; border: 1px solid #d0d7de; text-align: left;">\${datos[0][colIdx]}</th>\`;
  });
  tablaHtml += '</tr></thead><tbody>';

  filasFiltradas.forEach(fila => {
    tablaHtml += '<tr>';
    indicesColumnas.forEach(colIdx => {
      let valor = fila.valores[colIdx];
      if (valor instanceof Date) {
        valor = Utilities.formatDate(valor, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      }
      tablaHtml += \`<td style="background-color: \${fila.fondos[colIdx]}; color: \${fila.colores[colIdx]}; padding: 8px 10px; border: 1px solid #d0d7de;">\${valor}</td>\`;
    });
    tablaHtml += '</tr>';
  });
  tablaHtml += '</tbody></table>';

  // 5. Redactar y enviar el correo
  const primerNombre = nombreReal.split(' ')[0];
  const asunto = \`Tareas pendientes de gestionar - Consultora Financiera (\${nombreReal})\`;
  const cuerpoHtml = \`
    <div style="font-family: Arial, sans-serif; color: #222; line-height: 1.5;">
      <p>Hola <strong>\${primerNombre}</strong>,</p>
      <p>Te comparto el resumen filtrado de tus tareas pendientes y en curso según la hoja de seguimiento de la consultora financiera, para que puedas priorizarlas:</p>
      <br>
      \${tablaHtml}
      <br>
      <p>Por favor, revisa las fechas límite (especialmente las de prioridad <strong>Alta</strong>) y actualiza el estado en la hoja conforme vayas avanzando.</p>
      <p>Un saludo,<br><strong>Equipo de Coordinación Financiera</strong></p>
    </div>
  \`;

  GmailApp.sendEmail(emailDestino, asunto, '', { htmlBody: cuerpoHtml });
  ui.alert(\`✅ Correo enviado correctamente a \${nombreReal} (\${emailDestino}) con \${filasFiltradas.length} tareas pendientes.\`);
}`,
      },
    ],
  },
  {
    id: "taller-dashboard-financiero",
    titulo: "Dashboard financiero automático (Taller Mecánico)",
    categoria: "Sheets",
    etiquetas: ["Sheets", "Gráficos", "KPIs"],
    icono: "\u{1F4CA}",
    resumen:
      'Genera o actualiza de forma idempotente la pestaña "Dashboard Taller" con 4 tarjetas KPI vinculadas por fórmulas y 4 gráficos nativos a partir de la hoja "Datos Financieros".',
    queAprendi: [
      "Comprobar la existencia de la pestaña origen y limpiar gráficos/contenido previo antes de regenerar.",
      "Combinar celdas, dar formato numérico (€ y %) y conectar KPIs mediante fórmulas dinámicas.",
      "Crear gráficos combo, anillo (pieHole), barras horizontales y área con EmbeddedChartBuilder.",
      "Ocultar líneas de cuadrícula y actualizar la interfaz al instante con SpreadsheetApp.flush().",
    ],
    requisitos:
      'Pestaña "Datos Financieros" con totales anuales en fila 17 y datos en el rango A4:R17. Requiere permisos de Google Sheets.',
    urlRepo:
      "https://docs.google.com/spreadsheets/d/1kfMXDjHW_KF1BNgqBBR6cXaYLLLsQm_HQ7ncOvJyRtk/edit?usp=sharing",
    archivos: [
      {
        nombre: "Hoja de calculo",
        tipo: "iframe",
        url: "https://docs.google.com/spreadsheets/d/e/2PACX-1vS42lWuTyqwlkmtyTFcGTerogt2rfI8Y9xEi4aF-wl2T-UPKLehIc35_u3ae1Zz5lsXou5mN3gfGfYQ/pubhtml",
      },
      {
        nombre: "Código.gs",
        codigo: `/**
 * Crea un menú personalizado al abrir la hoja de cálculo.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🔧 Gestión Taller')
    .addItem('📊 Generar / Actualizar Dashboard', 'generarDashboardTaller')
    .addToUi();
}

/**
 * Genera o actualiza automáticamente la pestaña 'Dashboard Taller'
 * con tarjetas KPI y gráficos financieros a partir de 'Datos Financieros'.
 */
function generarDashboardTaller() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaDatos = ss.getSheetByName('Datos Financieros');

  if (!hojaDatos) {
    SpreadsheetApp.getUi().alert("No se encontró la pestaña 'Datos Financieros'.");
    return;
  }

  // Crear o limpiar la pestaña Dashboard
  let dashboard = ss.getSheetByName('Dashboard Taller');
  if (dashboard) {
    dashboard.clear();
    dashboard.getCharts().forEach(g => dashboard.removeChart(g));
  } else {
    dashboard = ss.insertSheet('Dashboard Taller', 0);
  }

  dashboard.setHiddenGridlines(true);

  // Encabezado principal
  dashboard.getRange('B2:M2').merge()
    .setValue('PANEL DE CONTROL FINANCIERO 2026 • TALLER MECÁNICO')
    .setBackground('#1d2d61')
    .setFontColor('#ffffff')
    .setFontFamily('Montserrat')
    .setFontSize(14)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  dashboard.setRowHeight(2, 46);

  // Tarjetas KPI superiores (conectadas a la fila 17 de Totales Anuales)
  const kpis = [
    { titulo: 'B4:D4', valor: 'B5:D6', texto: 'FACTURACIÓN ANUAL', formula: "='Datos Financieros'!F17", color: '#1d2d61', formato: '#,##0 €' },
    { titulo: 'E4:G4', valor: 'E5:G6', texto: 'BENEFICIO BRUTO', formula: "='Datos Financieros'!J17", color: '#344479', formato: '#,##0 €' },
    { titulo: 'H4:J4', valor: 'H5:J6', texto: 'BENEFICIO NETO', formula: "='Datos Financieros'!Q17", color: '#1b5e20', formato: '#,##0 €' },
    { titulo: 'K4:M4', valor: 'K5:M6', texto: 'MARGEN NETO %', formula: "='Datos Financieros'!R17", color: '#4a148c', formato: '0.0%' }
  ];

  kpis.forEach(k => {
    dashboard.getRange(k.titulo).merge()
      .setValue(k.texto)
      .setBackground(k.color)
      .setFontColor('#ffffff')
      .setFontFamily('Roboto')
      .setFontSize(9)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');

    dashboard.getRange(k.valor).merge()
      .setFormula(k.formula)
      .setNumberFormat(k.formato)
      .setBackground('#faf8ff')
      .setFontColor(k.color)
      .setFontFamily('Montserrat')
      .setFontSize(16)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(false, true, true, true, false, false, k.color, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });

  // Gráfico 1: Evolución Mensual
  const chartEvolucion = dashboard.newChart()
    .asComboChart()
    .addRange(hojaDatos.getRange('A4:A16'))
    .addRange(hojaDatos.getRange('F4:F16'))
    .addRange(hojaDatos.getRange('P4:P16'))
    .addRange(hojaDatos.getRange('Q4:Q16'))
    .setPosition(8, 2, 0, 0)
    .setOption('title', 'Evolución Mensual: Ingresos, Gastos Operativos y Beneficio Neto (€)')
    .setOption('series', {
      0: { type: 'bars', color: '#4c5c92', labelInLegend: 'Ingresos Totales' },
      1: { type: 'bars', color: '#c62828', labelInLegend: 'Gastos Operativos' },
      2: { type: 'line', color: '#1b5e20', lineWidth: 3, pointSize: 5, labelInLegend: 'Beneficio Neto' }
    })
    .setOption('legend', { position: 'top' })
    .setOption('width', 640)
    .setOption('height', 360)
    .build();
  dashboard.insertChart(chartEvolucion);

  // Gráfico 2: Distribución de Ingresos por Línea de Negocio
  const chartIngresos = dashboard.newChart()
    .asPieChart()
    .addRange(hojaDatos.getRange('B4:E4'))
    .addRange(hojaDatos.getRange('B17:E17'))
    .setTransposeRowsAndColumns(true)
    .setPosition(8, 8, 15, 0)
    .setOption('title', 'Distribución de Ingresos por Especialidad 2026')
    .setOption('pieHole', 0.45)
    .setOption('colors', ['#1d2d61', '#344479', '#5c6bc0', '#9fa8da'])
    .setOption('legend', { position: 'right' })
    .setOption('width', 520)
    .setOption('height', 360)
    .build();
  dashboard.insertChart(chartIngresos);

  // Gráfico 3: Desglose de Costes Directos
  const chartGastos = dashboard.newChart()
    .asBarChart()
    .addRange(hojaDatos.getRange('G4:H4'))
    .addRange(hojaDatos.getRange('G17:H17'))
    .setPosition(27, 2, 0, 0)
    .setOption('title', 'Costes Directos Anuales: Repuestos vs Consumibles (€)')
    .setOption('colors', ['#344479', '#7986cb'])
    .setOption('legend', { position: 'top' })
    .setOption('width', 560)
    .setOption('height', 300)
    .build();
  dashboard.insertChart(chartGastos);

  // Gráfico 4: Evolución del Margen Neto (%)
  const chartMargen = dashboard.newChart()
    .asAreaChart()
    .addRange(hojaDatos.getRange('A4:A16'))
    .addRange(hojaDatos.getRange('R4:R16'))
    .setPosition(27, 8, 15, 0)
    .setOption('title', 'Tendencia Mensual del Margen Neto (%)')
    .setOption('colors', ['#1b5e20'])
    .setOption('legend', { position: 'none' })
    .setOption('width', 580)
    .setOption('height', 300)
    .build();
  dashboard.insertChart(chartMargen);

  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert("✅ ¡Dashboard generado con éxito en la pestaña 'Dashboard Taller'!");
}`,
      },
    ],
  },
  {
    id: "barra-lateral-estilos",
    titulo: "Barra lateral de estilos personalizados (Google Sheets)",
    categoria: "HTML Service",
    etiquetas: ["HtmlService", "Bootstrap 5", "PropertiesService"],
    icono: "\u{1F58C}",
    resumen:
      "Complemento con barra lateral HTML que permite crear, guardar, aplicar y eliminar estilos de celda reutilizables (color de texto, fondo y tamaño de fuente) persistiendo los datos en el documento.",
    queAprendi: [
      "Comunicar HTML cliente y servidor Apps Script mediante google.script.run y withSuccessHandler().",
      "Crear y eliminar controles dinámicamente en el DOM (UF1842) sincronizando vistas previas de color.",
      "Guardar, cargar y eliminar propiedades del documento con PropertiesService.getDocumentProperties().",
      "Diferenciar entre limpiar solo formatos (clear({ formatOnly: true })) y borrar todo el rango seleccionado.",
    ],
    requisitos:
      'Requiere crear ambos archivos ("Código.gs" y "barraLateral.html") en el proyecto de Apps Script y otorgar permisos de Google Sheets.',
    urlRepo:
      "https://docs.google.com/spreadsheets/d/1u8BVjqC6hZPklRhgZQZU7vmlutwKneCSbB0ZWjAZN94/edit?usp=sharing",
    archivos: [
      {
        nombre: "Hoja de calculo",
        tipo: "iframe",
        url: "https://docs.google.com/spreadsheets/d/e/2PACX-1vTw7FwIdpR54MhAZrtdwJW2bCYGdlFfFYzbeIqWJwUG_Wd-BOqttmRsWgyq4Dmnk7HAKT2mXgfPgiOJ/pubhtml",
      },
      {
        nombre: "Código.gs",
        codigo: `let estilos_sheet = PropertiesService.getDocumentProperties();

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Menu Adrian')
    .addItem('Mostrar barra lateral', 'mostrarBarraLateral')
    .addToUi();
}

function mostrarBarraLateral() {
  let ui = HtmlService.createHtmlOutputFromFile('barraLateral').setTitle('Barra lateral Adrián');
  SpreadsheetApp.getUi().showSidebar(ui);
}

function aplicarEstilo(estilo) {
  let hojaActual = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  let celdas = hojaActual.getActiveRange();

  celdas.setFontColor(estilos_sheet.getProperty('colorLetra' + estilo))
    .setBackground(estilos_sheet.getProperty('colorFondo' + estilo))
    .setFontSize(estilos_sheet.getProperty('sizeFuente' + estilo));
}

function guardarEstilo(estilo) {
  let celda = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getActiveCell();

  estilos_sheet.setProperty('colorLetra' + estilo, celda.getFontColor())
    .setProperty('colorFondo' + estilo, celda.getBackground())
    .setProperty('sizeFuente' + estilo, celda.getFontSize() + ''); // Guardar como texto

  return {
    colorFondo: estilos_sheet.getProperty('colorFondo' + estilo),
    colorLetra: estilos_sheet.getProperty('colorLetra' + estilo)
  };
}

function cargarEstilos() {
  return estilos_sheet.getProperties();
}

function eliminarEstilo(estilo) {
  estilos_sheet.deleteProperty('colorLetra' + estilo);
  estilos_sheet.deleteProperty('colorFondo' + estilo);
  estilos_sheet.deleteProperty('sizeFuente' + estilo);
}

function borrarEstilos() {
  SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getActiveRange().clear({ formatOnly: true });
}

function borrarTodo() {
  SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getActiveRange().clear();
}`,
      },
      {
        nombre: "barraLateral.html",
        codigo: `<!DOCTYPE html>
<html>
<head>
  <base target="_top">
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.9/dist/css/bootstrap.min.css" rel="stylesheet">
  <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.13.2/font/bootstrap-icons.min.css">
  <style>
    .texto { width: auto; margin: 2px; color: white; text-align: center; font-weight: bold; }
  </style>
</head>
<body class="bg-dark">
  <img class="img-fluid p-3" src="https://lopegonzalez.es/wp-content/uploads/2024/01/image-9-1024x609.png" alt="Ilustración de cabecera">
  <p class="texto">Seleccione las celdas que quiera modificar antes de pulsar el botón:</p>
  <div class="d-flex flex-column m-2 align-items-center">
    <div id="cajaEstilos"></div>
    <div class="mt-5">
      <button class="btn btn-success" onclick="agregarEstilo()"><i class="bi bi-plus-circle"></i></button>
      <button class="btn btn-warning" onclick="google.script.run.borrarEstilos()">Borrar estilos</button>
      <button class="btn btn-danger" onclick="google.script.run.borrarTodo()"><i class="bi bi-trash"></i></button>
    </div>
  </div>
  <script>
    let estiloActual = 0;

    function agregarEstilo(numActual) {
      if (numActual == null) {
        estiloActual++;
        numActual = estiloActual;
      }
      const div = document.createElement('div');
      div.id = 'estilo' + numActual;

      const boton = document.createElement('button');
      boton.classList.add('btn', 'btn-primary', 'm-2', 'boton' + numActual);
      boton.textContent = 'Aplicar estilo';
      boton.onclick = () => google.script.run.aplicarEstilo(numActual);

      const botonPlus = document.createElement('button');
      botonPlus.classList.add('btn', 'btn-primary', 'boton' + numActual);
      botonPlus.onclick = () => guardarEstilo(numActual);

      const botonBorrar = document.createElement('button');
      botonBorrar.classList.add('btn', 'btn-danger');
      botonBorrar.onclick = () => {
        document.getElementById('estilo' + numActual).remove();
        google.script.run.eliminarEstilo(numActual);
      };

      botonPlus.innerHTML = '<i class="bi bi-plus-circle"></i>';
      botonBorrar.innerHTML = '<i class="bi bi-trash"></i>';

      div.append(botonPlus, boton, botonBorrar);
      document.getElementById('cajaEstilos').appendChild(div);
    }

    function guardarEstilo(numEstilo) {
      google.script.run.withSuccessHandler(function(objeto) {
        const botones = document.getElementsByClassName('boton' + numEstilo);
        Array.from(botones).forEach(boton => {
          boton.style.color = objeto.colorLetra;
          boton.style.backgroundColor = objeto.colorFondo;
        });
      }).guardarEstilo(numEstilo);
    }

    window.onload = function() {
      google.script.run.withSuccessHandler(function(objeto) {
        Object.keys(objeto).sort().forEach(propiedad => {
          if (!propiedad.startsWith('colorFondo') && !propiedad.startsWith('colorLetra')) return;
          const num = propiedad.slice(10);
          if (!document.getElementById('estilo' + num)) agregarEstilo(num);
          if (Number(num) > estiloActual) estiloActual = Number(num);

          const botones = document.getElementsByClassName('boton' + num);
          if (propiedad.startsWith('colorFondo')) {
            Array.from(botones).forEach(b => b.style.backgroundColor = objeto[propiedad]);
          } else {
            Array.from(botones).forEach(b => b.style.color = objeto[propiedad]);
          }
        });
      }).cargarEstilos();
    };
  <\/script>
</body>
</html>`,
      },
    ],
  },
  {
    id: "certificados-docs-pdf-email",
    titulo: "Combinar correspondencia: Certificados en Docs, PDF y Gmail",
    categoria: "Docs",
    etiquetas: ["Docs", "Drive", "PDF", "getValues"],
    icono: "\u{1F4C3}",
    resumen:
      "Versión optimizada con getValues() y setValues() que duplica una plantilla de Google Docs, sustituye marcadores desde un documento base, genera varios documentos sin copiar y pegar, exporta a PDF en Drive y envía cada certificado por correo marcando el estado en la hoja.",
    queAprendi: [
      "Optimizar lecturas y escrituras en Sheets usando getValues() y setValues() en bloque en lugar de consultar celda a celda.",
      "Duplicar plantillas con DriveApp, reemplazar marcadores con DocumentApp y exportar a PDF.",
      "Adjuntar PDFs en GmailApp.sendEmail() y controlar duplicados con una columna de verificación.",
      "Corregir errores reales de JavaScript como getDate() frente a getDay() y el alcance de variables.",
    ],
    requisitos:
      "Hoja con columnas A:H (Nombre, DNI, Curso, Empresa, Calificación, Check, Fecha, Email) y plantilla Docs con marcadores <<curso>>, <<empresa>>, <<nombre>>, <<dni>>, <<calific>>, <<fecha>> e imagen incrustada (revisar salto de página al exportar a PDF).",
    urlRepo:
      "https://drive.google.com/drive/folders/144aE1hDwPbmX--OBxrQG_-e5ASyHf2_V?usp=sharing",
    archivos: [
      {
        nombre: "Hoja de calculo",
        tipo: "iframe",
        url: "https://docs.google.com/spreadsheets/d/e/2PACX-1vSsm8i3OUotKoBr_fjDrmPzbN4sosVMQtiJhpj6Pc--_TnZr4iEzfnFPqVt-hdADxspWw3PkGihX0nW/pubhtml",
      },
      {
        nombre: "Código.gs (optimizado)",
        codigo: `const ID_PLANTILLA_DOC = '1Ew2lit-pwTl4xo_Ta_KJgc4GnBZwOPxYoB3-fbRY32Y';

function insertarDatos() {
  const ui = SpreadsheetApp.getUi();
  const respuesta = ui.alert(
    'Estás a punto de generar los documentos, pulsa SÍ para continuar',
    ui.ButtonSet.YES_NO
  );
  if (respuesta !== ui.Button.YES) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getActiveSheet();
  const ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) {
    ui.alert('No se han encontrado datos para generar documentos.');
    return;
  }

  // 1. Leer todo el bloque A2:H de una sola vez
  const numFilas = ultimaFila - 1;
  const datos = hoja.getRange(2, 1, numFilas, 8).getValues();
  const plantillaDoc = DriveApp.getFileById(ID_PLANTILLA_DOC);
  const fechaTexto = obtenerTextoFecha();
  const fechaHoy = new Date();

  let carpeta = null;
  let documentosGenerados = 0;
  let hayCambiosEnHoja = false;

  // 2. Procesar en memoria
  for (let i = 0; i < datos.length; i++) {
    const fila = datos[i];
    const nombre = String(fila[0] || '').trim();
    if (!nombre) break;
    if (fila[5] === true) continue;

    if (!carpeta) {
      const carpetaPadre = DriveApp.getFileById(ss.getId()).getParents().next();
      carpeta = carpetaPadre.createFolder('Certificados - ' + Utilities.formatDate(fechaHoy, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'));
    }

    const copiaDoc = plantillaDoc.makeCopy('Certificado - ' + nombre);
    const doc = DocumentApp.openById(copiaDoc.getId());
    const body = doc.getBody();
    body.replaceText('<<nombre>>', nombre);
    body.replaceText('<<dni>>', String(fila[1] || '').trim());
    body.replaceText('<<curso>>', String(fila[2] || '').trim());
    body.replaceText('<<empresa>>', String(fila[3] || '').trim());
    body.replaceText('<<calific>>', String(fila[4] ?? ''));
    body.replaceText('<<fecha>>', fechaTexto);
    doc.saveAndClose();

    const blobPdf = copiaDoc.getAs('application/pdf').setName('Certificado - ' + nombre + '.pdf');
    const archivoPdf = DriveApp.createFile(blobPdf);
    copiaDoc.moveTo(carpeta);
    archivoPdf.moveTo(carpeta);

    const emailDestino = String(fila[7] || '').trim();
    if (emailDestino) {
      const empresa = String(fila[3] || '').trim();
      GmailApp.sendEmail(
        emailDestino,
        'Certificado ' + empresa,
        'Enhorabuena ' + nombre + ', a continuación le adjuntamos el certificado realizado en la empresa ' + empresa + '.',
        { attachments: [archivoPdf] }
      );
    }

    fila[5] = true;
    fila[6] = fechaHoy;
    hayCambiosEnHoja = true;
    documentosGenerados++;
  }

  // 3. Escribir estados y fechas en bloque
  if (hayCambiosEnHoja) {
    hoja.getRange(2, 6, numFilas, 2).setValues(datos.map(f => [f[5], f[6]]));
  }

  ui.alert(
    documentosGenerados > 0
      ? 'Se han generado ' + documentosGenerados + ' documentos y sus respectivos PDFs.'
      : 'No se han encontrado datos pendientes para generar documentos.'
  );
}

function obtenerTextoFecha() {
  const fecha = new Date();
  const meses = [
    'enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio',
    'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'
  ];
  // Corregido: getDate() devuelve el día del mes (getDay() devolvía día de la semana)
  return 'Certificado emitido el día ' + fecha.getDate() + ' de ' + meses[fecha.getMonth()] + ' de ' + fecha.getFullYear();
}`,
      },
    ],
  },
];

/* =====================================================================
       Referencias al DOM y estado de la aplicación
       ===================================================================== */
const grid = document.getElementById("projects-grid");
const projectCount = document.getElementById("project-count");
const filterButtons = document.querySelectorAll(".filter-btn");

const modal = document.getElementById("project-modal");
const modalIcon = document.getElementById("modal-icon");
const modalTitle = document.getElementById("modal-title");
const modalBadge = document.getElementById("modal-badge");
const modalSummary = document.getElementById("modal-summary");
const modalLearnings = document.getElementById("modal-learnings");
const modalReq = document.getElementById("modal-req");
const modalTabs = document.getElementById("modal-tabs");
const modalCode = document.getElementById("modal-code");
const modalRepoLink = document.getElementById("modal-repo-link");
const copyCodeBtn = document.getElementById("copy-code-btn");
const copyFeedback = document.getElementById("copy-feedback");
const closeModalBtn = document.getElementById("modal-close");
const closeModalFooterBtn = document.getElementById("modal-close-footer");

const themeToggle = document.getElementById("theme-toggle");
const themeIcon = document.getElementById("theme-icon");
const themeLabel = document.getElementById("theme-label");

let ultimoElementoEnfocado = null;
let codigoActual = "";

// Visor de la hoja de cálculo (se coloca junto al bloque de código)
const bloqueCodigo = modalCode.closest("pre") || modalCode;
const visorHoja = document.createElement("iframe");
visorHoja.style.width = "100%";
visorHoja.style.height = "450px";
visorHoja.style.border = "0";
visorHoja.style.display = "none";
bloqueCodigo.after(visorHoja);

/* =====================================================================
       Tema Claro / Oscuro con persistencia en localStorage
       ===================================================================== */
function aplicarTema(tema) {
  document.documentElement.setAttribute("data-theme", tema);
  themeIcon.textContent = tema === "dark" ? "\u{1F31E}" : "\u{1F31B}";
  themeLabel.textContent = tema === "dark" ? "Claro" : "Oscuro";
  localStorage.setItem("portfolio-theme", tema);
}

const temaGuardado = localStorage.getItem("portfolio-theme");
aplicarTema(temaGuardado || "light");

themeToggle.addEventListener("click", () => {
  const actual = document.documentElement.getAttribute("data-theme");
  aplicarTema(actual === "dark" ? "light" : "dark");
});

/* =====================================================================
       Renderizado de tarjetas y filtrado
       ===================================================================== */
function renderizarProyectos(categoria) {
  const filtrados =
    categoria === "Todos"
      ? proyectos
      : proyectos.filter((p) => p.categoria === categoria);

  grid.innerHTML = "";

  filtrados.forEach((proyecto) => {
    const card = document.createElement("article");
    card.className = "card";

    const etiquetasHtml = proyecto.etiquetas
      .map((t) => `<span class="tag">${t}</span>`)
      .join("");

    card.innerHTML = `
          <div>
            <div class="card-top">
              <span class="card-icon" aria-hidden="true">${proyecto.icono}</span>
              <span class="card-badge">${proyecto.categoria}</span>
            </div>
            <h2>${proyecto.titulo}</h2>
            <p>${proyecto.resumen}</p>
            <div class="card-tags">${etiquetasHtml}</div>
          </div>
          <div class="card-actions">
            <button type="button" class="btn btn-primary" data-open="${proyecto.id}">Ver código y detalles</button>
          </div>
        `;

    card.querySelector("[data-open]").addEventListener("click", (e) => {
      abrirModal(proyecto, e.currentTarget);
    });

    grid.appendChild(card);
  });

  projectCount.textContent =
    filtrados.length === 1
      ? "Mostrando 1 proyecto"
      : `Mostrando ${filtrados.length} proyectos`;
}

filterButtons.forEach((btn) => {
  btn.addEventListener("click", () => {
    filterButtons.forEach((b) => b.setAttribute("aria-pressed", "false"));
    btn.setAttribute("aria-pressed", "true");
    renderizarProyectos(btn.dataset.filter);
  });
});

/* =====================================================================
       UF1843: Modal accesible con pestañas de archivos y cierre con Escape
       ===================================================================== */
function mostrarArchivoEnModal(archivos, indice) {
  const archivo = archivos[indice];
  const esHoja = archivo.tipo === "iframe";

  codigoActual = esHoja ? "" : archivo.codigo;
  modalCode.textContent = codigoActual;
  copyFeedback.textContent = "";

  if (esHoja) {
    visorHoja.title = archivo.nombre;
    // Solo recarga si la dirección es distinta
    if (visorHoja.getAttribute("src") !== archivo.url) {
      visorHoja.src = archivo.url;
    }
  }

  // Muestra la hoja o el código, según la pestaña
  visorHoja.style.display = esHoja ? "block" : "none";
  bloqueCodigo.style.display = esHoja ? "none" : "";
  copyCodeBtn.style.display = esHoja ? "none" : "";

  Array.from(modalTabs.querySelectorAll(".tab-btn")).forEach((tab, idx) => {
    tab.setAttribute("aria-selected", idx === indice ? "true" : "false");
  });
}

function abrirModal(proyecto, botonOrigen) {
  ultimoElementoEnfocado = botonOrigen;

  modalIcon.textContent = proyecto.icono;
  modalTitle.textContent = proyecto.titulo;
  modalBadge.textContent = proyecto.categoria;
  modalSummary.textContent = proyecto.resumen;
  modalReq.textContent = proyecto.requisitos;
  modalRepoLink.href = proyecto.urlRepo;

  modalLearnings.innerHTML = "";
  proyecto.queAprendi.forEach((item) => {
    const li = document.createElement("li");
    li.textContent = item;
    modalLearnings.appendChild(li);
  });

  modalTabs.innerHTML = "";
  proyecto.archivos.forEach((archivo, idx) => {
    const tab = document.createElement("button");
    tab.type = "button";
    tab.className = "tab-btn";
    tab.setAttribute("role", "tab");
    tab.setAttribute("aria-selected", idx === 0 ? "true" : "false");
    tab.textContent = archivo.nombre;
    tab.addEventListener("click", () =>
      mostrarArchivoEnModal(proyecto.archivos, idx),
    );
    modalTabs.appendChild(tab);
  });

  // Abre en el primer archivo de código: la hoja se ve al pulsar su pestaña
  const inicial = proyecto.archivos.findIndex((a) => a.tipo !== "iframe");
  mostrarArchivoEnModal(proyecto.archivos, inicial);

  modal.classList.add("is-open");
  modal.setAttribute("aria-hidden", "false");
  document.body.style.overflow = "hidden";
  closeModalBtn.focus();
}

function cerrarModal() {
  modal.classList.remove("is-open");
  modal.setAttribute("aria-hidden", "true");
  document.body.style.overflow = "";
  if (ultimoElementoEnfocado) {
    ultimoElementoEnfocado.focus();
  }
}

closeModalBtn.addEventListener("click", cerrarModal);
closeModalFooterBtn.addEventListener("click", cerrarModal);

modal.addEventListener("click", (e) => {
  if (e.target === modal) cerrarModal();
});

document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && modal.classList.contains("is-open")) {
    cerrarModal();
  }
});

/* Copiar código al portapapeles (compatible con iframes) */
copyCodeBtn.addEventListener("click", () => {
  const areaTemporal = document.createElement("textarea");
  areaTemporal.value = codigoActual;
  areaTemporal.style.position = "fixed";
  areaTemporal.style.opacity = "0";
  document.body.appendChild(areaTemporal);
  areaTemporal.select();

  try {
    document.execCommand("copy");
    copyFeedback.textContent = "¡Copiado!";
    setTimeout(() => {
      copyFeedback.textContent = "";
    }, 2500);
  } catch (err) {
    copyFeedback.textContent = "Error al copiar";
  }

  document.body.removeChild(areaTemporal);
});

// Inicialización
renderizarProyectos("Todos");

/* Progreso barra al hacer scroll por la pagina */
function avanceBarra() {
  const barra = document.querySelector(".progreso-scroll__barra"); //
  const etiquetaBody = document.querySelector("body");

  if (barra && etiquetaBody) {
    const alturaBody = etiquetaBody.offsetHeight;

    const scrollRealizado = window.scrollY;

    const alturaScroleable = alturaBody - window.innerHeight;

    const porcentajeRecorrido = (scrollRealizado / alturaScroleable) * 100;

    barra.style.width = porcentajeRecorrido + "%";
  }
}

window.addEventListener("scroll", avanceBarra);

/* Boton para subir hacia el principio de la pagina */
const botonSubir = document.querySelector(".boton-subir");

function mostrarBtnSubir() {
  const posY = parseInt(window.scrollY);
  if (posY >= 550) {
    botonSubir.style.display = "inline-block";
  } else {
    botonSubir.style.display = "none";
  }
  console.log(posY);
}

window.addEventListener("scroll", mostrarBtnSubir);
