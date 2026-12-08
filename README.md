# Red de textos

Pieza web interactiva: un mapa navegable de textos sobre un lienzo negro, organizado en tres zonas temáticas: **academia** (banda superior), **música** (grupo de la izquierda) y **literatura** (columna de la derecha). Cada zona se abre en subzonas: mía, argentina, latinoamericana y universal.

A distancia, los textos se ven como láminas superpuestas; al acercarse se separan hasta quedar legibles y el más cercano al cursor toma foco mientras el resto se atenúa. Los textos de música suman un **modo letra** con avance automático.

Sin frameworks, sin build, sin dependencias: HTML, CSS y JavaScript vanilla.

## Cómo verlo

Alcanza con abrir `index.html` en el navegador. Para trabajar cómodo conviene servir la carpeta:

```bash
python -m http.server 8765
```

Luego `http://127.0.0.1:8765`.

## Cómo se navega

- **Zoom**: rueda del mouse o pinch de trackpad, centrado en el cursor.
- **Desplazamiento**: clic y arrastre (la imagen sigue al cursor 1:1).
- **Foco**: el texto más cercano al cursor se destaca; el resto se atenúa sin desaparecer.
- **Modo letra**: al enfocar un texto de música aparece una ventana de lectura centrada en la línea activa (3 líneas antes y 3 después), que avanza sola cada segundo.
- La cámara queda acotada al lienzo: no se puede perder la página.
- No hay menú, botones ni texto de interfaz.

## Solo computadora

La página está pensada para navegarse con mouse o trackpad en una computadora. En celulares y tablets (punteros táctiles o pantallas de hasta 700 px) el mapa queda de fondo atenuado y encima aparece un aviso a pantalla completa en Anton que invita a abrirla en una computadora.

## Estructura

```
/
├── index.html          # escenario, capa de textos y panel de debug oculto
├── styles.css          # @font-face locales, fondo, tipografías, foco, modo letra
├── config.js           # cámara, zoom, separación, foco y letras
├── data/texts.js       # dataset generado — no editar a mano
├── js/app.js           # cámara, render, interpolación, foco, letras y loop
├── tools/build-data.py # lee el Excel y escribe data/texts.js
├── assets/fonts/       # Anton, Roboto Slab y Sofia Sans Condensed en woff2
└── PLAN.md             # decisiones de diseño y documentación técnica completa
```

`data/texts.js` ya está generado y versionado: el sitio funciona clonando el repo, sin Python ni Excel.

## Dataset y generación de datos

El origen es una planilla Excel (`dataset.xlsx`, columna 1 = id, 2 = categoría, 3 = texto) que **no** está en el repositorio. `tools/build-data.py` la lee y escribe `data/texts.js` con:

- categoría y estilo tipográfico de cada texto;
- su zona y subzona, derivadas del prefijo del id (ver *Zonas, subzonas y prefijos*);
- una posición en el layout legible, generada por zona, subzona y número; la vista inicial sale de comprimir ese mismo layout hacia el centro;
- las líneas de letra de los textos de música (`/` separa versos, `//` separa estrofas);
- los tramos con formato del Excel: negritas en academia y frases subrayadas en literatura.

Para regenerarlo hace falta Python 3 con `openpyxl`:

```bash
pip install openpyxl
python tools/build-data.py "ruta/al/dataset.xlsx"
```

Conviene correrlo solo si cambia el Excel o se mueven textos a mano en `tools/build-data.py`, y revisar después que el layout legible siga sin solapamientos.

### Zonas, subzonas y prefijos

El id de cada texto se compone de una inicial de zona, una segunda letra opcional de subzona y un número: `AU4`, `MA1`, `LL2`.

- **Zona**: `A` academia, `M` música, `L` literatura.
- **Subzona**: `M` mía, `A` argentina, `L` latinoamericana, `U` universal. Sin segunda letra, el texto pertenece a la zona sin subzona.
- **Número**: ordena los textos dentro de su subzona; por convención, el más bajo queda más cerca del centro del mapa.

| Prefijo | Zona | Subzona |
|---|---|---|
| `A` | academia | — |
| `AM` | academia | mía |
| `AA` | academia | argentina |
| `AL` | academia | latinoamericana |
| `AU` | academia | universal |
| `M` | música | — |
| `MM` | música | mía |
| `MA` | música | argentina |
| `ML` | música | latinoamericana |
| `MU` | música | universal |
| `L` | literatura | — |
| `LM` | literatura | mía |
| `LA` | literatura | argentina |
| `LL` | literatura | latinoamericana |
| `LU` | literatura | universal |

Para el mapa, las subzonas comparten el espacio de su zona: toda la academia ocupa la banda superior, toda la música el grupo de la izquierda y toda la literatura la columna de la derecha. Los textos de música (prefijo `M`) son los únicos que muestran el modo letra.

### Agregar un texto

Basta con sumar la fila al Excel y volver a correr el script. El texto entra en la zona y subzona que le marca el id, se ubica entre los de su serie respetando el orden de los números (los bajos quedan más cerca del centro) y el lienzo se agranda solo si hace falta. No hay coordenadas que mantener a mano: el encuadre inicial se recalcula comprimiendo el conjunto hacia el centro.

## Categorías tipográficas

| Categoría | Fuente | Cuerpo / interlineado | Color |
|---|---|---|---|
| A | Roboto Slab 400 | 8.5 / 8.5 px | `#efece3` |
| B | Anton 400, mayúsculas | 52 / 51 px | `#f4f2ea` |
| B-long | Anton 400, mayúsculas | 12 / 13 px | `#f4f2ea` |
| C | Roboto Slab 300 | 8 / 9.5 px | `#a85050` |

`B-long` es la variante de los textos B largos (más de 400 caracteres): mantiene el gesto display pero en un cuerpo que se puede leer dentro del mapa.

La zona de academia reemplaza la fuente de su categoría por **Sofia Sans Condensed** (mismo cuerpo, interlineado, color y mayúsculas) y respeta las palabras en negrita del Excel: al hacer zoom el resto del texto baja a 15 % y las negritas quedan a plena opacidad; al enfocar un texto, el resto baja a 8 % y sus negritas siguen visibles. En la vista general no se distinguen.

La zona de literatura respeta las **frases subrayadas** del Excel: van en rojo (`#a85050`) con la línea de subrayado siempre visible y, al hacer zoom, respiran con un fade in/out de 5 segundos entre 100 % y 10 %, desfasadas por texto, mientras el resto del bloque se atenúa. Al enfocar un texto, su propia frase respira más suave (100 % ↔ 55 %) y las frases de los demás mantienen el efecto completo. Además, la literatura usa un interlineado 20 % más alto que su categoría para que el subrayado no toque el renglón siguiente.

## Parámetros de desarrollo

- `?debug=1` o tecla `D`: panel de ajuste en vivo.
- `?layout=read`: fuerza el layout legible completo.
- `?layout=overlap`: fuerza el layout superpuesto.
- `?zoom=1.45&x=480&y=1900&focus=MA5`: abre en un punto y con un texto enfocado.
- `?v=N` en los assets de `index.html`: subir el número al modificar CSS o JS, para que el navegador no mezcle versiones cacheadas.

## Créditos

Tipografías: [Anton](https://fonts.google.com/specimen/Anton), [Roboto Slab](https://fonts.google.com/specimen/Roboto+Slab) y [Sofia Sans Condensed](https://fonts.google.com/specimen/Sofia+Sans+Condensed), servidas localmente en `assets/fonts/` (licencia SIL Open Font License).
