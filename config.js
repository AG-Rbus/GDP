// Configuración inicial de talleres y encargados.
// PRUEBA DE CONCEPTO: nombres ficticios. No publicar nombres reales en GitHub Pages.
// "hoja" tiene que coincidir EXACTO con el nombre de la hoja del encargado en el Excel
// (es lo que usa la macro ImportarEvaluaciones para saber dónde cargar).
// Desde la app (engranaje) se pueden agregar o quitar encargados; eso queda guardado
// solo en el celular y no modifica este archivo.
window.CONFIG = {
  talleres: [
    {
      id: "STE",
      nombre: "Stefani",
      encargados: [
        { hoja: "TARIFA", nombre: "Tarifa, Marcelo" },
        { hoja: "MARIA", nombre: "Maria, Antonio" },
        { hoja: "RAHI", nombre: "Rahi, Rodrigo" },
        { hoja: "ACUÑA", nombre: "Acuña, Carlos" },
        { hoja: "FALCON", nombre: "Falcon, Hernan" }
      ]
    },
    {
      id: "LAQ",
      nombre: "La Quinta",
      encargados: [
        { hoja: "SOSA", nombre: "Sosa, Facundo" },
        { hoja: "ACOSTA", nombre: "Acosta, Marcelo" },
        { hoja: "CUEVA", nombre: "Cueva, Leonardo"},
        { hoja: "SOTELO", nombre: "Sotelo, Jorge"}
      ]
    }
  ]
};
