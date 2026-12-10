# App de gestión de piso (prueba de concepto)

Web estática para evaluar en el celular la gestión de piso de los encargados. No usa servidor ni base de datos: genera archivos que se guardan en OneDrive y la macro `ImportarEvaluaciones` del Excel los carga.

## Archivos
- `index.html`, `styles.css`, `app.js`: la app.
- `config.js`: talleres y encargados iniciales. **En la prueba de concepto los nombres son ficticios.** No publiques nombres reales en GitHub Pages.

## Qué genera cada evaluación
| Archivo | Para qué |
|---|---|
| `AAAA-MM-DD_HOJA_evaluacion.csv` | Una fila con el puntaje de las 8 misiones (0 a 1). Es el archivo que importa la macro. |
| `AAAA-MM-DD_HOJA_detalle.csv` | Cada pregunta con su valor, comentario y fotos. Queda como respaldo y evidencia. |
| `AAAA-MM-DD_HOJA_Mision_Qn_k.jpg` | Fotos de evidencia, achicadas a 1600 px. |

## Cómo se calcula
- **Seguridad**: 5 preguntas de 0/10/20 % o NA. "Último accidente en cartelera" vale 20 si es Sí y 0 si es No, sin NA.
- **Resto de las misiones**: 4 preguntas de 0/10/25 % o NA.
- **Misión**: suma de sus preguntas. Si todas son NA, queda vacía, igual que en la hoja Interfaz del Excel.
- **Promedio de la evaluación**: promedio de las misiones que no quedaron vacías.
- **Comentario**: obligatorio cuando una pregunta no llega al máximo o cuando el último accidente es No.

## Probar en la PC
Desde esta carpeta:
```
python -m http.server 8765 --bind 127.0.0.1
```
Después abrí http://localhost:8765. El botón "Compartir a OneDrive" solo aparece en el celular; en la PC está "Descargar".

## Paso a producción
La versión de uso real la aloja Sistemas en infraestructura de la empresa y el código va al repositorio corporativo. Recién ahí se cargan en `config.js` los encargados reales, con el nombre de hoja exacto del Excel.
