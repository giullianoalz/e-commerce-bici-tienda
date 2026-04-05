function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Essenza | Premium Cycling Gear') // Nombre que aparece en la pestaña del navegador
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Lee los productos de la pestaña "Productos"
 */
function getProductos() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // Es mejor llamar a la hoja por nombre para evitar errores
    let hoja = ss.getSheetByName("Productos"); 
    
    // Si por alguna razón no se llama "Productos", busca la primera
    if (!hoja) hoja = ss.getSheets()[0]; 
    
    const datos = hoja.getDataRange().getValues();
    datos.shift(); // Elimina los encabezados (Fila 1)
    
    // Filtramos filas vacías por si acaso
    return datos.filter(fila => fila[0] !== ""); 
  } catch (e) {
    return "Error al leer Excel: " + e.toString();
  }
}

/**
 * Registra el pedido en la pestaña "Pedidos" (Modo Manual)
 */
function procesarCompra(datosCliente) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hojaPedidos = ss.getSheetByName("Pedidos");
    
    // Si no existe la pestaña "Pedidos", la crea con sus encabezados
    if (!hojaPedidos) {
      hojaPedidos = ss.insertSheet("Pedidos");
      hojaPedidos.appendRow(["Fecha", "Producto", "Talla", "Cliente", "Teléfono", "Estado"]);
      hojaPedidos.getRange("1:1").setFontWeight("bold").setBackground("#f3f3f3");
    }
    
    // Registra los datos que vienen del formulario
    hojaPedidos.appendRow([
      new Date(), 
      datosCliente.producto, 
      datosCliente.talla,
      datosCliente.nombre, 
      datosCliente.telefono,
      "Pendiente de pago" // Estado inicial para tu control manual
    ]);
    
    return "¡Registro guardado exitosamente!";
  } catch (e) {
    return "Error al registrar: " + e.toString();
  }
}
