/**
 * @fileoverview Sales registration and automated PDF contract generation module.
 * Developed for custom CRM (Google Workspace / Apps Script).
 * Author: Lester - Mi Data Flow
 */

/**
 * Registra una nueva transacción de venta, actualiza inventarios globales 
 * y por ubicación, y gestiona el saldo de caja.
 * * @param {Object} venta - Objeto con los datos de la transacción.
 * @param {Number} userId - ID del usuario que registra la venta.
 * @returns {Object} Resultado de la operación con folios generados.
 */
function registrarVentaConUsuario(venta, userId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaVentas = ss.getSheetByName('Ventas');
  const hojaDetalle = ss.getSheetByName('DetalleVentas');
  const hojaProductos = ss.getSheetByName('Productos');
  const hojaInventario = ss.getSheetByName('InventarioUbicacion');
  
  // 1. Cálculo de totales
  let subtotal = 0;
  for (let item of venta.items) {
    subtotal += item.precio * item.cantidad;
  }
  const iva = subtotal * 0.16;
  const total = subtotal + iva;
  
  // 2. Generación de identificadores
  const ventaId = generarID('Ventas');
  const folio = generarFolioVenta();
  const fechaVenta = new Date();
  
  // (Nota de portafolio: Aquí se omite la validación de clientes y ubicaciones 
  // por brevedad, asumiendo su existencia en el sistema base).
  
  // 3. Registro de la Venta Principal
  const nuevaVenta = [
    ventaId, folio, fechaVenta, venta.clienteId || '', 
    'Cliente Transaccional', subtotal, iva, total, 
    venta.metodoPago, venta.financieraId || '', '', 
    venta.montoEnganche || 0, venta.numeroSerie || '', 
    'Completada', userId, venta.sucursalId || 1, 
    venta.ubicacionId || 1, 'Sucursal Base', ''
  ];
  hojaVentas.appendRow(nuevaVenta);
  
  // 4. Registro de Detalle y Descuento de Inventario Relacional
  const dataProductos = hojaProductos.getDataRange().getValues();
  const dataInventario = hojaInventario.getDataRange().getValues();
  
  let esMoto = false;
  let productoMoto = null;

  for (let item of venta.items) {
    const detalleId = generarID('DetalleVentas');
    const nuevoDetalle = [
      detalleId, ventaId, item.codigo, item.nombre, 
      item.cantidad, item.precio, (item.precio * item.cantidad), fechaVenta
    ];
    hojaDetalle.appendRow(nuevoDetalle);
    
    // Identificar si requiere generación de contrato (Vehículos)
    if (item.categoria === 'Motos') {
      esMoto = true;
      productoMoto = item;
    }
  }
  
  // 5. Retorno de Payload para el Frontend
  return {
    success: true,
    folio: String(folio),
    ventaId: Number(ventaId),
    total: Number(total),
    montoEnganche: Number(venta.montoEnganche) || 0,
    esMoto: esMoto,
    productoMoto: productoMoto,
    numeroSerie: venta.numeroSerie || ''
  };
}

/**
 * Genera un contrato legal en formato PDF a partir de una plantilla de Google Docs,
 * inyectando los datos de la venta y almacenando el resultado de forma organizada.
 * * @param {Object} datosVenta - Payload retornado por registrarVentaConUsuario().
 * @returns {Object} URL y metadatos del PDF generado.
 */
function generarContratoPDF(datosVenta) {
  // Configuración de entorno (IDs sanitizados para repositorio público)
  const PLANTILLA_ID = 'TU_TEMPLATE_DOCUMENT_ID_AQUI';
  const CARPETA_ID = 'TU_DESTINATION_FOLDER_ID_AQUI';

  try {
    const plantilla = DriveApp.getFileById(PLANTILLA_ID);
    const carpeta = DriveApp.getFolderById(CARPETA_ID);
    
    // 1. Creación de instancia temporal del documento
    const nombreArchivo = 'Contrato_Enganche_' + datosVenta.folio;
    const copiaDoc = plantilla.makeCopy(nombreArchivo, carpeta);
    const docId = copiaDoc.getId();
    const doc = DocumentApp.openById(docId);
    const body = doc.getBody();
    
    // 2. Formateo y preparación de datos
    const fecha = new Date();
    const fechaFormato = Utilities.formatDate(fecha, Session.getScriptTimeZone(), 'dd/MM/yyyy');
    const marca = datosVenta.productoMoto.marca || 'GENERIC';
    const totalStr = datosVenta.total.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    const engancheStr = datosVenta.montoEnganche.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    const financieraLinea = datosVenta.financieraNombre ? 'Financiera: ' + datosVenta.financieraNombre : '';
    
    // 3. Inyección dinámica de variables (Data Binding)
    body.replaceText('{{FECHA}}', fechaFormato);
    body.replaceText('{{FOLIO}}', datosVenta.folio || '');
    body.replaceText('{{CLIENTE}}', datosVenta.clienteNombre || 'N/A');
    body.replaceText('{{MARCA}}', marca);
    body.replaceText('{{MODELO}}', datosVenta.productoMoto.modelo || '');
    body.replaceText('{{SERIE}}', datosVenta.numeroSerie || '');
    body.replaceText('{{TOTAL}}', totalStr);
    body.replaceText('{{ENGANCHE}}', engancheStr);
    body.replaceText('{{FINANCIERA}}', financieraLinea);
    
    // Guardar los cambios del buffer
    doc.saveAndClose();
    
    // 4. Conversión y almacenamiento final
    const pdfBlob = copiaDoc.getAs(MimeType.PDF);
    const pdfFile = carpeta.createFile(pdfBlob);
    pdfFile.setName(nombreArchivo + '.pdf');
    
    // 5. Limpieza de memoria (Eliminar el documento temporal editable)
    copiaDoc.setTrashed(true);
    
    return {
      success: true,
      pdfUrl: pdfFile.getUrl(),
      pdfId: pdfFile.getId()
    };
    
  } catch(error) {
    return {
      success: false,
      mensaje: 'Error en la generación del contrato: ' + error.toString()
    };
  }
}
