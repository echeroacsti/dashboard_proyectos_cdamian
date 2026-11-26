// Configuración del lector de Excel.
// Si cambian los nombres del archivo, la hoja o los encabezados, se ajusta solo aquí.

export default {
  // Carpeta con el Excel, relativa a la raíz del proyecto.
  // Se puede sobrescribir con la variable de entorno DATOS_BASE_DIR.
  carpeta: 'DATOS_BASE',

  // Nombre del archivo. Si es null, se usa el .xlsx/.xlsm más reciente de la carpeta.
  archivo: 'Ventas Proyectos.xlsx',

  // Nombre de la hoja (se compara sin tildes ni mayúsculas).
  hoja: 'Ventas Proyectos',

  // Campo del visor -> encabezados posibles en el Excel (sin distinguir tildes ni mayúsculas).
  // Solo estas columnas llegan al visor. Para publicar más columnas, agrégalas aquí
  // y úsalas en public/index.html.
  columnas: {
    comercial: ['Comercial'],
    pais: ['País', 'Pais'],
    estado: ['Estado de proyecto', 'Estado'],
    cliente: ['Cliente'],
    facturacion: ['Facturación', 'Facturacion'],
    mes: ['MES', 'Mes'],
    anio: ['AÑO', 'Año', 'Anio'],
    venta_soles: ['Valor Venta Soles'],
    costo_soles: ['Costo Soles'],
    utilidad: ['Utilidad'],
    utilidad_operativa: ['Utilidad Operativa'],
  },

  // Columnas sin las que no se puede construir el visor.
  obligatorias: ['cliente', 'venta_soles'],

  // Campos de texto cuyas variantes de mayúsculas/espacios se unifican
  // (por ejemplo "cerrado" y "Cerrado" pasan a ser una sola categoría).
  camposTexto: ['comercial', 'pais', 'estado', 'cliente', 'facturacion'],

  // Campos numéricos (importes).
  camposNumero: ['venta_soles', 'costo_soles', 'utilidad', 'utilidad_operativa'],
};
