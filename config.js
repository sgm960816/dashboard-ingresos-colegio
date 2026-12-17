// =====================================================================
//  CONFIGURACIÓN DEL DASHBOARD DE INGRESOS
//  Puedes cambiar los textos que están entre comillas. Respeta las comas
//  y las comillas; si algo se rompe, vuelve a la versión anterior en GitHub.
// =====================================================================
window.CONFIG = {

  // ¿Con qué fecha se decide el MES del ingreso?
  //   "pago"    = FECHA PAGO (si está vacía, se usa FECHA EMISIÓN)
  //   "emision" = siempre FECHA EMISIÓN
  mesSegun: "pago",

  // Títulos de las columnas tal como aparecen en el Excel de SieWeb.
  // (Se buscan sin importar mayúsculas, tildes ni espacios extra.)
  columnas: {
    fechaEmision: "FECHA EMISIÓN",
    tipoDoc: "TIPO DE DOC",
    comprobante: "COMPROBANTE DE",   // abarca SERIE y NÚMERO
    codigo: "CODIGO",
    cliente: "CLIENTE",
    fechaPago: "FECHA PAGO",
    formaPago: "FORMA DE PAGO",
    canalPago: "CANAL DE PAGO",
    concepto: "CONCEPTO",
    baseImponible: "BASE IMPONIBLE",
    importeInafecto: "IMPORTE INAFECTO",
    igv: "IGV",
    importeTotal: "IMPORTE TOTAL",
    referencia: "REFERENCIA"         // abarca FECHA, T/D, SERIE y NÚMERO
  },

  // Nombre que se muestra para cada canal de pago.
  // A la izquierda: el código tal como viene en SieWeb. A la derecha: cómo quieres verlo.
  canales: {
    "01-BCP": "BCP - Cuenta 01",
    "02-BCP": "BCP - Cuenta 02",
    "03-BCP": "BCP - Cuenta 03",
    "06-PEFECTIVO": "PagoEfectivo"
  },
  sinCanal: "Sin canal",
  sinFormaPago: "Sin forma de pago",

  // Tipos de documento.
  tiposDoc: {
    "01": "Factura",
    "03": "Boleta",
    "07": "Nota de crédito"
  },
  tipoNotaCredito: "07",
  // Si una nota de crédito viniera con monto positivo, se vuelve negativa.
  notaCreditoSiempreNegativa: true,

  // Renombrar categorías (opcional). Ejemplo:
  //   "CUOTA DE INGRESO FRACCIONADA": "CUOTA DE INGRESO"
  // juntaría ambas en una sola categoría.
  renombrarCategorias: {
  },

  // Colores de los gráficos (tonos apagados). Se usan en este orden.
  colores: [
    "#4E6E81", "#A3B1BF", "#8C7A6B", "#6F8F72",
    "#C2A878", "#7D6E8C", "#B07A6E", "#9AA5A0"
  ],

  // Cuántos clientes mostrar en el ranking antes de "Ver más".
  clientesPorPagina: 50
};
