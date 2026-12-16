# Excel para Ian

Página de práctica de Excel (fórmulas y funciones en español), en un solo archivo HTML sin dependencias.

## Qué tiene

- **Repaso**: tarjetas de funciones + reglas de oro.
- **Quiz**: 10 preguntas de teoría (fórmula vs función, punto y coma, punto vs coma, fijar celdas con `$`/F4).
- **El examen**: una hoja tipo examen; escribís cada fórmula y se corrige sola.
- **Desafío**: hoja de notas de alumnos con las mismas funciones + CONTAR.SI.
- Puntos, progreso guardado en el navegador (localStorage) y confeti.

## Archivos

- `src.html`: la página con el placeholder `/*ENGINE*/`.
- `engine.js`: mini motor de fórmulas estilo Excel en español (SUMA, PROMEDIO, MAX, MIN, SI, O, Y, INDICE, COINCIDIR, CONTAR.SI, `&`, comparaciones; separador `;`, coma decimal).
- `build.py`: arma `index.html` metiendo `engine.js` dentro de `src.html`. Si cambiás alguno de los dos, corré `python build.py`.
- `index.html`: el archivo que se publica.
