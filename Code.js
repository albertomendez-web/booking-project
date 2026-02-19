
// ===================================================================================
// PARTE 1: APLICACIÓN WEB (Visor de Archivos - lo que ya teníamos)
// ===================================================================================

/**
 * Función principal que sirve la página web 'index.html'.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index.html')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .setTitle("Visor de Archivos de Drive");
}

/**
 * Obtiene los datos de los archivos para mostrarlos en la tabla de la web.
 * @returns {Array<Object>} Una lista de objetos de archivo.
 */
function getFilesData() {
  const folderId = "1vFDX8qr7cTTkGODI3-WMM67S2FWcfXY8";
  const folder = DriveApp.getFolderById(folderId);
  const files = folder.getFiles();
  const fileList = [];
  
  while (files.hasNext()) {
    const file = files.next();
    fileList.push({
      name: file.getName(),
      url: file.getUrl(),
      lastUpdated: file.getLastUpdated().toLocaleDateString(), 
      type: getFriendlyFileType(file.getMimeType()) 
    });
  }
  
  fileList.sort((a, b) => a.name.localeCompare(b.name));
  return fileList;
}

/**
 * Convierte el tipo MIME de un archivo a un nombre amigable.
 * @param {string} mimeType El tipo MIME.
 * @returns {string} El nombre amigable.
 */
function getFriendlyFileType(mimeType) {
  if (mimeType.includes('spreadsheet')) return 'Hoja de Cálculo';
  if (mimeType.includes('document')) return 'Documento';
  if (mimeType.includes('pdf')) return 'PDF';
  return 'Archivo';
}


// ===================================================================================
// PARTE 2: NUEVA AUTOMATIZACIÓN (Vincular Facturas con PDFs)
// ===================================================================================

/**
 * Lee una hoja de cálculo, busca los PDFs correspondientes a los números de factura
 * y escribe un enlace al PDF en una nueva columna.
 * 
 * Para usarla: Selecciona 'vincularFacturasConPdfs' en el menú y haz clic en 'Ejecutar'.
 */
function vincularFacturasConPdfs() {
  // --- Configuración ---
  const SPREADSHEET_ID = "1PM5oVH1qEA6tf0dSFkxtj3IBnOgRbn3l";
  const SHEET_NAME = "Sheet1"; // ¡IMPORTANTE! Revisa que este sea el nombre exacto de tu pestaña.
  const FOLDER_ID = "1vFDX8qr7cTTkGODI3-WMM67S2FWcfXY8";
  const INVOICE_COLUMN = 2; // Columna B para números de factura (A=1, B=2, C=3...)
  const LINK_COLUMN = 3;    // Columna C donde se escribirán los enlaces a los PDFs.
  // ---------------------

  try {
    // 1. Conectar con la hoja de cálculo y leer los datos
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    if (!sheet) {
      throw new Error(`No se encontró la pestaña "${SHEET_NAME}". Por favor, verifica el nombre.`);
    }
    const dataRange = sheet.getDataRange();
    const values = dataRange.getValues();

    // 2. Crear un mapa de todos los PDFs en la carpeta para una búsqueda rápida
    const folder = DriveApp.getFolderById(FOLDER_ID);
    const files = folder.getFilesByType(MimeType.PDF);
    const pdfMap = new Map();
    while (files.hasNext()) {
      const file = files.next();
      pdfMap.set(file.getName(), file.getUrl());
    }
    Logger.log(`Se encontraron ${pdfMap.size} archivos PDF en la carpeta.`);

    // 3. Buscar coincidencias y preparar los enlaces para escribir
    const linksToWrite = [];
    let matchesFound = 0;

    for (let i = 0; i < values.length; i++) {
      const invoiceNumber = values[i][INVOICE_COLUMN - 1].toString().trim();
      let foundLink = '';

      if (invoiceNumber) {
        // Buscamos un PDF que contenga el número de factura en su nombre
        for (const [pdfName, pdfUrl] of pdfMap.entries()) {
          if (pdfName.includes(invoiceNumber)) {
            foundLink = pdfUrl;
            matchesFound++;
            break; // Nos detenemos al encontrar la primera coincidencia
          }
        }
      }
      linksToWrite.push([foundLink]);
    }
    
    Logger.log(`Se encontraron ${matchesFound} coincidencias entre facturas y PDFs.`);

    // 4. Escribir TODOS los enlaces en la hoja de cálculo de una sola vez (muy eficiente)
    if (linksToWrite.length > 0) {
      sheet.getRange(1, LINK_COLUMN, linksToWrite.length, 1).setValues(linksToWrite);
      // Añadir un encabezado a la nueva columna si no existe
      if (!values[0][LINK_COLUMN - 1]) {
        sheet.getRange(1, LINK_COLUMN).setValue("Enlace al PDF");
      }
      SpreadsheetApp.getUi().alert('¡Proceso completado! Se han añadido los enlaces en la columna C.');
    }

  } catch (e) {
    Logger.log(`ERROR: ${e.message}`);
    SpreadsheetApp.getUi().alert(`Ha ocurrido un error: ${e.message}`);
  }
}
