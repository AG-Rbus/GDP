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
        { hoja: "GOMEZ", nombre: "Gómez, Hugo" },
        { hoja: "PEREYRA", nombre: "Pereyra, Luis" },
        { hoja: "SOSA", nombre: "Sosa, Marta" },
        { hoja: "LEDESMA", nombre: "Ledesma, Raúl" },
        { hoja: "RIOS", nombre: "Ríos, Ana" }
      ]
    },
    {
      id: "NOR",
      nombre: "Taller Norte (ejemplo)",
      encargados: [
        { hoja: "PAZ", nombre: "Paz, Carlos" },
        { hoja: "VERA", nombre: "Vera, Julia" }
      ]
    }
  ]
};
