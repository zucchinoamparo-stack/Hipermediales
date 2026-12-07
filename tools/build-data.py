"""Genera data/texts.js a partir del Excel del dataset.

Uso:
    python tools/build-data.py

El Excel vive fuera del proyecto; la ruta se puede pasar por argumento:
    python tools/build-data.py "C:/ruta/al/dataset.xlsx"

El layout se calcula solo: cada zona ocupa una franja (academia arriba, música a
la izquierda, literatura a la derecha), cada subzona arma su bloque y dentro de
cada bloque los textos se ordenan por número, con el más bajo pegado al centro
del mapa.
"""

import json
import math
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DEST = ROOT / "data" / "texts.js"
DEFAULT_SOURCE = Path(r"C:\Users\zucch\OneDrive\Documentos\Hipermediales\dataset.xlsx")

# Aire alrededor del conjunto y entre bloques (px de diseño).
MARGIN = 140
GAP_X = 90
GAP_Y = 90
# Alto máximo de una columna antes de abrir otra dentro del mismo bloque.
MAX_COLUMN_HEIGHT = 1150

CATEGORIES = {
    "A": {
        "fontFamily": "'Roboto Slab', Rockwell, serif",
        "fontSize": 8.5,
        "fontWeight": 400,
        "lineHeight": 8.5,
        "letterSpacing": "0em",
        "color": "#efece3",
        "textTransform": "none",
    },
    "B": {
        "fontFamily": "'Anton', 'Arial Narrow', Impact, sans-serif",
        "fontSize": 52,
        "fontWeight": 400,
        "lineHeight": 51,
        "letterSpacing": "-0.01em",
        "color": "#f4f2ea",
        "textTransform": "uppercase",
    },
    "C": {
        "fontFamily": "'Roboto Slab', Rockwell, serif",
        "fontSize": 8,
        "fontWeight": 300,
        "lineHeight": 9.5,
        "letterSpacing": "0em",
        "color": "#a85050",
        "textTransform": "none",
    },
    # Variante legible de B para textos largos: conserva Anton en mayúsculas y
    # el color, pero con un cuerpo que permite leerlos dentro del mapa.
    "B-long": {
        "fontFamily": "'Anton', 'Arial Narrow', Impact, sans-serif",
        "fontSize": 12,
        "fontWeight": 400,
        "lineHeight": 13,
        "letterSpacing": "-0.01em",
        "color": "#f4f2ea",
        "textTransform": "uppercase",
    },
}

# Los textos B de más de esta cantidad de caracteres se muestran con la
# variante legible; los B breves conservan el cuerpo display de 52 px.
B_LONG_THRESHOLD = 400

# Ancho de columna según zona y categoría. La academia conserva el ancho con el
# que se publicó (párrafos con sus saltos originales); música y literatura usan
# columnas más angostas porque sus párrafos se cortan a 8 palabras.
WIDTH_BY_ZONE = {
    "academia": {"A": 420, "B": 760, "B-long": 520, "C": 460},
    "musica": {"A": 320, "B": 500, "B-long": 360, "C": 330},
    "literatura": {"A": 320, "B": 500, "B-long": 360, "C": 330},
}

# Los párrafos de música y literatura se cortan en líneas de esta cantidad
# exacta de palabras enteras.
WORDS_PER_LINE = 8

# Alto extra de la autoría al pie: dos líneas en blanco más la línea del nombre.


# Zonas: cada una tiene una esquina interior (la más cercana al centro del
# mapa), una dirección de crecimiento y un ancho de franja.
ZONES = {
    "academia": {
        "flow": "rows-up",
        "inner": (400, 1150),
        "span": 2400,
        "subzones": ["AM", "AA", "AL", "AU"],
        "label": "academia",
    },
    "musica": {
        "flow": "cols-left",
        "inner": (1050, 1240),
        "max_height": 1150,
        "subzones": ["MM", "MA", "ML", "MU"],
        "label": "música",
    },
    "literatura": {
        "flow": "cols-right",
        "inner": (1650, 1240),
        "max_height": 1150,
        "subzones": ["LM", "LA", "LL", "LU"],
        "label": "literatura",
    },
}

# La vista inicial mantiene el centro de cada zona en su lugar y comprime los
# textos de cada zona hacia adentro: se pisan entre sí, pero las zonas quedan
# separadas y el centro libre. Academia ya se lee bien con 0.55; música y
# literatura se aprietan un poco más para que el pisado se note parejo.
OVERLAP_COMPRESSION = {"academia": 0.28, "musica": 0.30, "literatura": 0.30}

# Inicial del id -> zona.
ZONE_BY_INITIAL = {"A": "academia", "M": "musica", "L": "literatura"}

# Nombre de la subzona, para el campo theme del dataset.
SUBZONE_NAMES = {
    "M": "mia",
    "A": "argentina",
    "L": "latinoamericana",
    "U": "universal",
}

# Correcciones puntuales de saltos de línea perdidos en el Excel.
LINE_FIXES = {
    "You want it darkerHineni, hineni": "You want it darker\nHineni, hineni",
    "Come with meIn the demonstration of this evidence": (
        "Come with me\nIn the demonstration of this evidence"
    ),
}


def normalize(text):
    text = text.replace("_x000B_", "\n").replace("\x0b", "\n")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    # Varios textos académicos vienen copiados de PDF con tabulaciones entre
    # palabras; se convierten en espacios normales.
    text = text.replace("\t", " ")
    for wrong, right in LINE_FIXES.items():
        text = text.replace(wrong, right)
    return "\n".join(line.rstrip() for line in text.split("\n")).strip()


def zone_for(text_id):
    up = text_id.upper()
    return ZONE_BY_INITIAL.get(up[:1], "academia")


def subzone_for(text_id):
    up = text_id.upper()
    return up[:2] if len(up) > 1 else up[:1]


def theme_for(text_id):
    zone = zone_for(text_id)
    sub = subzone_for(text_id)
    letter = sub[-1]
    if len(sub) == 2 and letter in SUBZONE_NAMES:
        return f"{zone}-{SUBZONE_NAMES[letter]}"
    return zone


def is_lyrics(text_id):
    return text_id.upper().startswith("M")


def number_for(text_id):
    digits = "".join(ch for ch in text_id if ch.isdigit())
    return int(digits) if digits else 0


def readable_lines(text):
    """Devuelve las líneas tal como se muestran en el modo letra.

    Algunos textos del Excel usan "/" como separador de verso y "//" como
    separación de estrofa; el resto ya viene con saltos de línea reales.
    """
    prepared = text.replace("//", "\n\n")
    lines = []
    for raw_line in prepared.split("\n"):
        if "/" in raw_line:
            lines.extend(part.strip() for part in raw_line.split("/"))
        else:
            lines.append(raw_line.rstrip())
    return lines


def wrap_words(text, per_line=WORDS_PER_LINE):
    """Corta cada párrafo en líneas de `per_line` palabras enteras."""
    out = []
    for paragraph in text.split("\n"):
        words = paragraph.split()
        if not words:
            out.append("")
            continue
        for start in range(0, len(words), per_line):
            out.append(" ".join(words[start : start + per_line]))
    return "\n".join(out)


def estimate_height(text, category, width, has_author=False):
    """Alto aproximado del bloque, para reservar lugar sin solapamientos.

    No reemplaza la medición del navegador: sobreestima un poco a propósito
    para que el aire entre bloques se mantenga.
    """
    style = CATEGORIES[category]
    size = style["fontSize"]
    line_height = style["lineHeight"]
    anton = style["fontFamily"].startswith("'Anton'")
    char_width = size * (0.50 if anton else 0.55) * 1.06
    per_line = max(6, int(width / char_width))
    lines = 0
    for raw in text.split("\n"):
        if not raw.strip():
            lines += 1
        else:
            lines += max(1, math.ceil(len(raw) / per_line))
    total = lines * line_height
    if has_author:
        total += 2 * line_height + 10
    return total


def pack_rows(items, x0, y_bottom, span):
    """Filas que crecen hacia arriba desde y_bottom. Primera fila = más cercana
    al centro. Devuelve centros y alto total."""
    rows, current, current_w = [], [], 0
    for item in items:
        add = item["width"] if not current else item["width"] + GAP_X
        if current and current_w + add > span:
            rows.append(current)
            current, current_w = [], 0
            add = item["width"]
        current.append(item)
        current_w += add
    if current:
        rows.append(current)

    positions = {}
    y_cursor = y_bottom
    for row in rows:
        row_h = max(item["height"] for item in row)
        row_w = sum(item["width"] for item in row) + GAP_X * (len(row) - 1)
        x_cursor = x0 + max(0, (span - row_w) / 2)
        for item in row:
            positions[item["id"]] = (x_cursor + item["width"] / 2, y_cursor - row_h / 2)
            x_cursor += item["width"] + GAP_X
        y_cursor -= row_h + GAP_Y
    total_h = y_bottom - (y_cursor + GAP_Y)
    return positions, total_h


def pack_columns(items, x_edge, y_top, direction, max_height=MAX_COLUMN_HEIGHT):
    """Columnas de ítems apilados; direction -1 crece a la izquierda, +1 a la
    derecha. Devuelve centros y ancho total."""
    columns, current, current_h = [], [], 0
    for item in items:
        add = item["height"] if not current else item["height"] + GAP_Y
        if current and current_h + add > max_height:
            columns.append(current)
            current, current_h = [], 0
            add = item["height"]
        current.append(item)
        current_h += add
    if current:
        columns.append(current)

    column_widths = [max(item["width"] for item in column) for column in columns]
    block_w = sum(column_widths) + GAP_X * (len(columns) - 1)
    x_cursor = x_edge if direction > 0 else x_edge - block_w

    positions = {}
    for column, column_w in zip(columns, column_widths):
        y_cursor = y_top
        for item in column:
            positions[item["id"]] = (x_cursor + column_w / 2, y_cursor + item["height"] / 2)
            y_cursor += item["height"] + GAP_Y
        x_cursor += column_w + GAP_X
    return positions, block_w


def overlaps(entries):
    """Pares de bloques cuyos rectángulos se tocan (solo para avisar)."""
    rects = [
        (
            entry["id"],
            entry["readable"]["x"] - entry["width"] / 2,
            entry["readable"]["y"] - entry["height"] / 2,
            entry["readable"]["x"] + entry["width"] / 2,
            entry["readable"]["y"] + entry["height"] / 2,
        )
        for entry in entries
    ]
    found = []
    for i, a in enumerate(rects):
        for b in rects[i + 1 :]:
            dx = min(a[3], b[3]) - max(a[1], b[1])
            dy = min(a[4], b[4]) - max(a[2], b[2])
            if dx > 1 and dy > 1:
                found.append((a[0], b[0], round(dx), round(dy)))
    return found


def main():
    source = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_SOURCE
    wb = openpyxl.load_workbook(source, data_only=True)
    ws = wb[wb.sheetnames[0]]

    raw_rows = []
    for row in range(2, ws.max_row + 1):
        raw_id = ws.cell(row, 1).value
        if not raw_id:
            continue
        raw_rows.append(
            (
                str(raw_id).strip(),
                str(ws.cell(row, 2).value or "").strip().upper(),
                normalize(ws.cell(row, 3).value or ""),
                str(ws.cell(row, 4).value or "").strip(),
            )
        )

    # Categoría final declarada (los B largos ya convertidos a B-long). Una
    # categoría vacía se hereda de la serie solo si la serie tiene al menos
    # tres textos declarados y todos coinciden; si no, va como A.
    declared = {}
    for text_id, category, content, _ in raw_rows:
        final = category
        if final == "B" and len(content) > B_LONG_THRESHOLD:
            final = "B-long"
        if final:
            declared.setdefault(subzone_for(text_id), []).append(final)
    inferred = {}
    for text_id, category, _, _ in raw_rows:
        if category:
            continue
        series = set(declared.get(subzone_for(text_id), []))
        if len(series) == 1 and len(declared.get(subzone_for(text_id), [])) >= 3:
            inferred[text_id] = next(iter(series))
        else:
            inferred[text_id] = "A"

    entries = []
    for text_id, category, content, author in raw_rows:
        category = category or inferred.get(text_id, "A")
        if category == "B" and len(content) > B_LONG_THRESHOLD:
            category = "B-long"
        if category not in CATEGORIES:
            category = "A"
        width = WIDTH_BY_ZONE[zone_for(text_id)][category]
        # La academia vuelve al párrafo original (saltos del Excel + ajuste por
        # ancho); música y literatura se cortan a 8 palabras por línea.
        if zone_for(text_id) == "academia":
            wrapped = content
        else:
            wrapped = wrap_words(content)
        verse_lines = readable_lines(content) if is_lyrics(text_id) else None
        # Los textos de música se muestran como versos (modo letra), no con el
        # corte a 8 palabras: el alto se estima sobre lo que realmente se ve.
        shown = "\n".join(verse_lines) if verse_lines else wrapped
        entries.append(
            {
                "id": text_id,
                "category": category,
                "theme": theme_for(text_id),
                "zone": zone_for(text_id),
                "subzone": subzone_for(text_id),
                "lyrics": is_lyrics(text_id),
                "width": width,
                "height": estimate_height(shown, category, width, bool(author)),
                "content": wrapped,
                "content_raw": content,
                "verse_lines": verse_lines,
                "author": author,
            }
        )

    # Layout legible: por zona, ordenado por subzona y número ascendente. Los
    # ids bajos quedan primero, es decir pegados al centro del mapa; los altos
    # se van al fondo de la franja.
    for zone_name, setup in ZONES.items():
        items_of_zone = sorted(
            [e for e in entries if e["zone"] == zone_name],
            key=lambda e: (
                setup["subzones"].index(e["subzone"]) if e["subzone"] in setup["subzones"] else 99,
                number_for(e["id"]),
                e["id"],
            ),
        )
        if not items_of_zone:
            continue
        cursor_x, cursor_y = setup["inner"]
        if setup["flow"] == "rows-up":
            positions, _ = pack_rows(items_of_zone, cursor_x, cursor_y, setup["span"])
        elif setup["flow"] == "cols-left":
            positions, _ = pack_columns(
                items_of_zone, cursor_x, cursor_y, -1, setup["max_height"]
            )
        else:
            positions, _ = pack_columns(
                items_of_zone, cursor_x, cursor_y, 1, setup["max_height"]
            )
        for entry in items_of_zone:
            entry["readable"] = {
                "x": round(positions[entry["id"]][0], 1),
                "y": round(positions[entry["id"]][1], 1),
            }

    # Vista inicial: cada zona se comprime hacia su propio centro, así los
    # textos de una misma zona se pisan como láminas pero las tres zonas
    # quedan separadas y el centro del mapa sigue libre.
    for zone_name in ZONES:
        items_of_zone = [e for e in entries if e["zone"] == zone_name]
        if not items_of_zone:
            continue
        center_x = (
            min(e["readable"]["x"] for e in items_of_zone)
            + max(e["readable"]["x"] for e in items_of_zone)
        ) / 2
        center_y = (
            min(e["readable"]["y"] for e in items_of_zone)
            + max(e["readable"]["y"] for e in items_of_zone)
        ) / 2
        for entry in items_of_zone:
            entry["overlap"] = {
                "x": round(
                    center_x + (entry["readable"]["x"] - center_x) * OVERLAP_COMPRESSION[zone_name], 1
                ),
                "y": round(
                    center_y + (entry["readable"]["y"] - center_y) * OVERLAP_COMPRESSION[zone_name], 1
                ),
            }

    # Lienzo: se calcula desde el contenido real (legible y superpuesto) más
    # un margen, así crece solo cuando entran textos nuevos.
    min_x = min(e["readable"]["x"] - e["width"] / 2 for e in entries)
    max_x = max(e["readable"]["x"] + e["width"] / 2 for e in entries)
    min_y = min(e["readable"]["y"] - e["height"] / 2 for e in entries)
    max_y = max(e["readable"]["y"] + e["height"] / 2 for e in entries)
    min_x = min(min_x, min(e["overlap"]["x"] - e["width"] / 2 for e in entries))
    max_x = max(max_x, max(e["overlap"]["x"] + e["width"] / 2 for e in entries))
    min_y = min(min_y, min(e["overlap"]["y"] - e["height"] / 2 for e in entries))
    max_y = max(max_y, max(e["overlap"]["y"] + e["height"] / 2 for e in entries))

    shift_x = MARGIN - min_x
    shift_y = MARGIN - min_y
    for entry in entries:
        entry["readable"]["x"] = round(entry["readable"]["x"] + shift_x, 1)
        entry["readable"]["y"] = round(entry["readable"]["y"] + shift_y, 1)
        entry["overlap"]["x"] = round(entry["overlap"]["x"] + shift_x, 1)
        entry["overlap"]["y"] = round(entry["overlap"]["y"] + shift_y, 1)

    design = {
        "width": int(math.ceil(max_x - min_x + 2 * MARGIN)),
        "height": int(math.ceil(max_y - min_y + 2 * MARGIN)),
        "background": "#000000",
    }

    texts = []
    for index, entry in enumerate(entries):
        item = {
            "id": entry["id"],
            "category": entry["category"],
            "theme": entry["theme"],
            "lyrics": entry["lyrics"],
            "width": entry["width"],
            "z": 10 + index,
            "overlap": entry["overlap"],
            "readable": entry["readable"],
            "content": entry["content"],
            "author": entry["author"],
        }
        if entry["lyrics"]:
            item["lines"] = entry["verse_lines"] or readable_lines(entry["content_raw"])
        texts.append(item)

    payload = {"design": design, "categories": CATEGORIES, "texts": texts}
    lines = [
        "// Archivo generado por tools/build-data.py — no editar a mano.",
        "window.TEXT_NETWORK = " + json.dumps(payload, ensure_ascii=False, indent=2) + ";",
        "",
    ]
    DEST.parent.mkdir(parents=True, exist_ok=True)
    DEST.write_text("\n".join(lines), encoding="utf-8")

    print(f"{DEST} — {len(texts)} textos, lienzo {design['width']}×{design['height']}")
    for zone_name, setup in ZONES.items():
        ids = [e["id"] for e in entries if e["zone"] == zone_name]
        print(f"  {setup['label']:10} {len(ids):2}  {' '.join(ids)}")
    issues = overlaps(entries)
    if issues:
        print("  solapamientos estimados:")
        for a, b, dx, dy in issues:
            print(f"    {a} / {b}  ({dx}×{dy} px)")
    else:
        print("  sin solapamientos estimados")


if __name__ == "__main__":
    main()
