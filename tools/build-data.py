"""Genera data/texts.js a partir del Excel del dataset.

Uso:
    python tools/build-data.py

El Excel vive fuera del proyecto; la ruta se puede pasar por argumento:
    python tools/build-data.py "C:/ruta/al/dataset.xlsx"

El layout se calcula en dos tiempos. Primero se arma un orden legible: cada zona
ocupa una franja (academia arriba, música a la izquierda, literatura a la
derecha), cada subzona arma su bloque y dentro de cada bloque los textos se
ordenan por número, con el más bajo pegado al centro del mapa. Después ese orden
se "despeina" con una relajación (ver `forest_layout`): los textos orbitan su
lugar y se reparten el aire de forma despareja, con racimos y claros, que es el
layout que publica el sitio.
"""

import json
import math
import random
import sys
from pathlib import Path

import openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock

ROOT = Path(__file__).resolve().parent.parent
DEST = ROOT / "data" / "texts.js"
DEFAULT_SOURCE = Path(r"C:\Users\zucch\OneDrive\Documentos\Hipermediales\dataset.xlsx")
# Medidas reales de los textos tomadas en el navegador. El despeinado necesita
# los altos verdaderos (los estimados no alcanzan para que nada se pise).
METRICS = Path(__file__).resolve().parent / "text-metrics.json"

# Aire alrededor del conjunto y entre bloques (px de diseño).
MARGIN = 160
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

# Tipografía propia de una zona: reemplaza a la de la categoría sin tocar el
# tamaño, el interlineado, el color ni las mayúsculas de cada texto.
ZONE_FONTS = {
    "academia": "'Sofia Sans Condensed', 'Roboto Slab', serif",
}

# La literatura lleva más aire entre líneas para que el subrayado no pise el
# renglón siguiente. Se aplica sobre el interlineado de la categoría.
ZONE_LINE_SCALE = {
    "literatura": 1.2,
}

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

# Despeinado del layout legible. Academia y música se relajan en una primera
# pasada; literatura se vuelve a despeinar en una segunda pasada (con A y M como
# obstáculos fijos) para que su desorden no mueva ni un píxel las otras zonas.
FOREST_SEED = 20261207
FOREST_LITERATURE_SEED = 918273
FOREST_SIGMA = {"academia": 265, "musica": 285, "literatura": 285}
FOREST_STEPS = 1500
FOREST_LITERATURE_STEPS = 1100
# Radio del hueco central: ningún texto se monta sobre el centro del mapa.
CENTER_CLEAR = 430
# LA1 se apoya junto a este texto (quedaba demasiado lejos de su subzona).
LA1_ANCHOR = "LA4"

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


def rich_runs(value):
    """Tramos (texto, negrita, subrayado) del valor de una celda, con formato."""
    if isinstance(value, CellRichText):
        runs = []
        for block in value:
            if isinstance(block, TextBlock):
                font = block.font
                bold = bool(font is not None and font.b)
                underline = bool(font is not None and font.u)
                runs.append((block.text, bold, underline))
            else:
                runs.append((str(block), False, False))
        return runs
    return [(str(value or ""), False, False)]


def visible_stream(text):
    """Texto sin espacios y la posición original de cada carácter visible.

    El corte a 8 palabras solo mueve los espacios (agrega saltos de línea y
    colapsa los existentes), así que comparar los caracteres visibles permite
    ubicar un tramo del Excel en el texto ya cortado.
    """
    chars = []
    positions = []
    for index, char in enumerate(text):
        if not char.isspace():
            chars.append(char)
            positions.append(index)
    return "".join(chars), positions


def format_spans(value, content, attribute):
    """Intervalos [inicio, fin) del texto normalizado con el formato pedido.

    `attribute` es "b" (negrita) o "u" (subrayado). El Excel reparte los
    formatos en tramos sueltos; se ubican en el texto ya normalizado buscando
    cada tramo en orden, sin que los saltos de línea corran los índices.
    """
    if not isinstance(value, CellRichText):
        return []

    stream, positions = visible_stream(content)
    cursor = 0
    spans = []
    for text, bold, underline in rich_runs(value):
        wanted = bold if attribute == "b" else underline
        if not wanted:
            continue
        core = "".join(char for char in text if not char.isspace())
        if not core:
            continue
        at = stream.find(core, cursor)
        if at < 0:
            continue
        spans.append((positions[at], positions[at + len(core) - 1] + 1))
        cursor = at + len(core)

    merged = []
    for start, end in spans:
        if merged and start <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], end))
        else:
            merged.append((start, end))
    return merged


def remap_spans(spans, source, target):
    """Lleva intervalos de `source` a `target` (mismo texto sin espacios)."""
    if not spans or source == target:
        return spans

    _, source_positions = visible_stream(source)
    _, target_positions = visible_stream(target)
    if len(source_positions) != len(target_positions):
        return []

    def to_target(index, is_end=False):
        count = 0
        while count < len(source_positions) and source_positions[count] < index:
            count += 1
        if is_end:
            return target_positions[count - 1] + 1 if count else 0
        if count >= len(target_positions):
            return len(target)
        return target_positions[count]

    return [(to_target(start), to_target(end, True)) for start, end in spans]


def styled_runs(content, bold=(), underline=()):
    """Tramos listos para el navegador, con negrita y subrayado a la vez."""
    cuts = {0, len(content)}
    for spans in (bold, underline):
        for start, end in spans:
            cuts.add(start)
            cuts.add(end)
    cuts = sorted(cuts)

    runs = []
    for start, end in zip(cuts, cuts[1:]):
        if end <= start:
            continue
        run = {"t": content[start:end]}
        if any(a <= start and end <= b for a, b in bold):
            run["b"] = True
        if any(a <= start and end <= b for a, b in underline):
            run["u"] = True
        if (
            runs
            and runs[-1].get("b") == run.get("b")
            and runs[-1].get("u") == run.get("u")
        ):
            runs[-1]["t"] += run["t"]
        else:
            runs.append(run)
    return runs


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


def estimate_height(text, category, width, has_author=False, line_height=None):
    """Alto aproximado del bloque, para reservar lugar sin solapamientos.

    No reemplaza la medición del navegador: sobreestima un poco a propósito
    para que el aire entre bloques se mantenga.
    """
    style = CATEGORIES[category]
    size = style["fontSize"]
    leading = line_height or style["lineHeight"]
    anton = style["fontFamily"].startswith("'Anton'")
    char_width = size * (0.50 if anton else 0.55) * 1.06
    per_line = max(6, int(width / char_width))
    lines = 0
    for raw in text.split("\n"):
        if not raw.strip():
            lines += 1
        else:
            lines += max(1, math.ceil(len(raw) / per_line))
    total = lines * leading
    if has_author:
        total += 2 * leading + 10
    return total


def line_height_for(zone_name, category):
    """Interlineado final del texto, con el aire extra de su zona."""
    base = CATEGORIES[category]["lineHeight"]
    return round(base * ZONE_LINE_SCALE.get(zone_name, 1), 1)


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


def overlaps(entries, metrics=None):
    """Pares de bloques cuyos rectángulos se tocan (solo para avisar)."""
    metrics = metrics or {}
    rects = []
    for entry in entries:
        measured = metrics.get(entry["id"], {})
        width = measured.get("width", entry["width"])
        height = measured.get("height", entry["height"])
        rects.append(
            (
                entry["id"],
                entry["readable"]["x"] - width / 2,
                entry["readable"]["y"] - height / 2,
                entry["readable"]["x"] + width / 2,
                entry["readable"]["y"] + height / 2,
            )
        )
    found = []
    for i, a in enumerate(rects):
        for b in rects[i + 1 :]:
            dx = min(a[3], b[3]) - max(a[1], b[1])
            dy = min(a[4], b[4]) - max(a[2], b[2])
            if dx > 1 and dy > 1:
                found.append((a[0], b[0], round(dx), round(dy)))
    return found


def load_metrics():
    """Medidas reales por id (ancho/alto). Vacío si el archivo no está."""
    if not METRICS.exists():
        return {}
    data = json.loads(METRICS.read_text(encoding="utf-8"))
    return {item["id"]: item for item in data.get("items", [])}


def rect_overlap(a, b, margin):
    """Solape de dos rectángulos sumando un aire extra alrededor (px)."""
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    ox = (aw + bw) / 2 + margin - abs(ax - bx)
    oy = (ah + bh) / 2 + margin - abs(ay - by)
    return ox, oy


def forest_layout(entries, metrics):
    """Despeina el layout legible y devuelve las posiciones finales.

    Cada texto parte de su lugar en el bloque, recibe un empujón al azar y se
    relaja: una atracción suave lo devuelve a su zona, la repulsión de
    rectángulos le abre aire y el centro del mapa queda despejado. El azar es
    fijo (FOREST_SEED), así que regenerar siempre da el mismo dibujo.
    """
    items = []
    for entry in entries:
        measured = metrics.get(entry["id"], {})
        items.append(
            {
                "id": entry["id"],
                "zone": entry["zone"],
                "x": entry["readable"]["x"],
                "y": entry["readable"]["y"],
                "tx": entry["readable"]["x"],
                "ty": entry["readable"]["y"],
                "w": measured.get("width", entry["width"]),
                "h": measured.get("height", entry["height"]),
            }
        )

    min_x = min(i["x"] - i["w"] / 2 for i in items)
    max_x = max(i["x"] + i["w"] / 2 for i in items)
    min_y = min(i["y"] - i["h"] / 2 for i in items)
    max_y = max(i["y"] + i["h"] / 2 for i in items)
    map_center = ((min_x + max_x) / 2, (min_y + max_y) / 2)

    rnd = random.Random(FOREST_SEED)
    for item in items:
        sigma = FOREST_SIGMA[item["zone"]]
        item["x"] += rnd.gauss(0, sigma)
        item["y"] += rnd.gauss(0, sigma)
        item["rot"] = 0.0
        # Cada texto pide un aire distinto: unos quedan pegados y otros dejan un
        # claro alrededor. Algunos reciben un extra grande, como un hueco.
        space = rnd.uniform(0.45, 1.85)
        if rnd.random() < 0.15:
            space += rnd.uniform(0.9, 1.7)
        item["space"] = space
        item["phase"] = rnd.uniform(0, 2 * math.pi)

    def relax(moving_ids, steps, pull):
        for step in range(steps):
            for item in items:
                if item["id"] not in moving_ids:
                    continue
                fx = (item["tx"] - item["x"]) * pull
                fy = (item["ty"] - item["y"]) * pull
                # pequeña oscilación orgánica
                fx += math.sin(step * 0.035 + item["phase"]) * 0.3
                fy += math.cos(step * 0.031 + item["phase"]) * 0.3

                dx = item["x"] - map_center[0]
                dy = item["y"] - map_center[1]
                dist = math.hypot(dx, dy)
                if dist < CENTER_CLEAR:
                    push = (CENTER_CLEAR - dist) * 0.05
                    fx += dx / max(1.0, dist) * push
                    fy += dy / max(1.0, dist) * push

                item["fx"] = fx
                item["fy"] = fy

            for i, a in enumerate(items):
                for b in items[i + 1 :]:
                    a_moving = a["id"] in moving_ids
                    b_moving = b["id"] in moving_ids
                    if not a_moving and not b_moving:
                        continue
                    if a["zone"] == b["zone"]:
                        margin = 64 * (a["space"] + b["space"]) / 2
                    else:
                        margin = 150
                    ox, oy = rect_overlap(
                        (a["x"], a["y"], a["w"], a["h"]),
                        (b["x"], b["y"], b["w"], b["h"]),
                        margin,
                    )
                    if ox <= 0 or oy <= 0:
                        continue
                    if ox < oy:
                        sx = 1 if a["x"] >= b["x"] else -1
                        if a_moving:
                            a["fx"] += sx * ox * 0.55
                        if b_moving:
                            b["fx"] -= sx * ox * 0.55
                    else:
                        sy = 1 if a["y"] >= b["y"] else -1
                        if a_moving:
                            a["fy"] += sy * oy * 0.55
                        if b_moving:
                            b["fy"] -= sy * oy * 0.55

            for item in items:
                if item["id"] not in moving_ids:
                    continue
                mx = max(-16, min(16, item.pop("fx")))
                my = max(-16, min(16, item.pop("fy")))
                item["x"] += mx
                item["y"] += my

    # Primera pasada: todas las zonas se despeinan a la vez.
    relax({i["id"] for i in items}, FOREST_STEPS, 0.0040)

    # Segunda pasada, solo literatura: su propio azar y A/M fijas como
    # obstáculos, para que el desorden de L no mueva ni un píxel las otras dos.
    rnd_lit = random.Random(FOREST_LITERATURE_SEED)
    literature = [i for i in items if i["zone"] == "literatura"]
    for item in literature:
        item["x"] += rnd_lit.gauss(0, 360)
        item["y"] += rnd_lit.gauss(0, 360)
        space = rnd_lit.uniform(0.25, 1.45)
        if rnd_lit.random() < 0.35:
            space += rnd_lit.uniform(2.0, 5.0)
        item["space"] = space
    relax({i["id"] for i in literature}, FOREST_LITERATURE_STEPS, 0.0014)

    # LA1 queda lejos de su subzona: lo apoyamos junto a LA4, en el hueco libre
    # más cercano. El resto de los textos no se mueve.
    la1 = next((i for i in items if i["id"] == "LA1"), None)
    anchor = next((i for i in items if i["id"] == LA1_ANCHOR), None)
    la1_from = (la1["x"], la1["y"]) if la1 else (0.0, 0.0)

    if la1 and anchor:

        def la1_free(x, y):
            half_w, half_h = la1["w"] / 2, la1["h"] / 2
            for other in items:
                if other is la1:
                    continue
                margin = 48 if other["zone"] == la1["zone"] else 150
                if (
                    abs(x - other["x"]) < half_w + other["w"] / 2 + margin
                    and abs(y - other["y"]) < half_h + other["h"] / 2 + margin
                ):
                    return False
            return True

        best = None
        # Siempre arriba de LA4: se sube desde el ancla en pasos de la grilla
        # del bosque y se toma el primer lugar libre, corrido apenas a los
        # costados si justo arriba no entra nada.
        offsets = [0, -25, 25, -50, 50, -75, 75, -100, 100]
        for gy in range(-25, -701, -25):
            for gx in offsets:
                x = anchor["x"] + gx
                y = anchor["y"] + gy
                if la1_free(x, y):
                    best = (x, y)
                    break
            if best:
                break
        if best:
            la1["x"], la1["y"] = best

    # Normalizar al margen.
    min_x = min(i["x"] - i["w"] / 2 for i in items)
    max_x = max(i["x"] + i["w"] / 2 for i in items)
    min_y = min(i["y"] - i["h"] / 2 for i in items)
    max_y = max(i["y"] + i["h"] / 2 for i in items)
    shift_x = MARGIN - min_x
    shift_y = MARGIN - min_y
    for item in items:
        item["x"] += shift_x
        item["y"] += shift_y

    # Vista inicial: cada zona se comprime hacia su propio centro. El centro de
    # literatura se calcula con LA1 en su lugar anterior para que el encuadre de
    # entrada no cambie por la reubicación.
    by_zone = {}
    for item in items:
        by_zone.setdefault(item["zone"], []).append(item)
    zone_centers = {}
    for zone, group in by_zone.items():
        sum_x = sum(i["x"] for i in group)
        sum_y = sum(i["y"] for i in group)
        if zone == "literatura" and la1:
            sum_x += la1_from[0] + shift_x - la1["x"]
            sum_y += la1_from[1] + shift_y - la1["y"]
        zone_centers[zone] = (sum_x / len(group), sum_y / len(group))
    for item in items:
        center = zone_centers[item["zone"]]
        factor = OVERLAP_COMPRESSION[item["zone"]]
        item["ox"] = center[0] + (item["x"] - center[0]) * factor
        item["oy"] = center[1] + (item["y"] - center[1]) * factor

    # Lienzo desde el contenido real (legible y superpuesto) más el margen.
    all_x = []
    all_y = []
    for item in items:
        for x, y in ((item["x"], item["y"]), (item["ox"], item["oy"])):
            all_x += [x - item["w"] / 2, x + item["w"] / 2]
            all_y += [y - item["h"] / 2, y + item["h"] / 2]
    design = {
        "width": int(math.ceil(max(all_x) - min(all_x) + 2 * MARGIN)),
        "height": int(math.ceil(max(all_y) - min(all_y) + 2 * MARGIN)),
        "background": "#000000",
    }
    return items, design


def main():
    source = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_SOURCE
    wb = openpyxl.load_workbook(source, data_only=True, rich_text=True)
    ws = wb[wb.sheetnames[0]]

    raw_rows = []
    raw_values = {}
    for row in range(2, ws.max_row + 1):
        raw_id = ws.cell(row, 1).value
        if not raw_id:
            continue
        text_id = str(raw_id).strip()
        value = ws.cell(row, 3).value
        raw_values[text_id] = value
        raw_rows.append(
            (
                text_id,
                str(ws.cell(row, 2).value or "").strip().upper(),
                normalize(str(value) if value is not None else ""),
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
        # Los formatos del Excel viajan como tramos para que el navegador los
        # pueda destacar sin perder el resto del texto: negritas en academia,
        # frases subrayadas en literatura (que respiran al hacer zoom).
        zone_name = zone_for(text_id)
        line_height = line_height_for(zone_name, category)
        raw_value = raw_values.get(text_id)
        bold_spans = []
        underline_spans = []
        if zone_name == "academia":
            bold_spans = format_spans(raw_value, content, "b")
        elif zone_name == "literatura":
            underline_spans = remap_spans(
                format_spans(raw_value, content, "u"), content, wrapped
            )
        runs = []
        if bold_spans or underline_spans:
            runs = styled_runs(wrapped, bold_spans, underline_spans)
        entries.append(
            {
                "id": text_id,
                "category": category,
                "theme": theme_for(text_id),
                "zone": zone_name,
                "subzone": subzone_for(text_id),
                "lyrics": is_lyrics(text_id),
                "width": width,
                # El alto de layout conserva el interlineado de la categoría:
                # el aire extra de literatura es visual y no debe mover el
                # bosque aprobado (las zonas A y M quedan fijas).
                "height": estimate_height(shown, category, width, bool(author)),
                "lineHeight": line_height,
                "content": wrapped,
                "content_raw": content,
                "verse_lines": verse_lines,
                "runs": runs,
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

    # Despeinado: del orden legible al bosque que publica el sitio.
    metrics = load_metrics()
    items, design = forest_layout(entries, metrics)
    by_id = {item["id"]: item for item in items}
    for entry in entries:
        item = by_id[entry["id"]]
        entry["readable"] = {"x": round(item["x"], 1), "y": round(item["y"], 1)}
        entry["overlap"] = {"x": round(item["ox"], 1), "y": round(item["oy"], 1)}
        entry["rotation"] = round(item["rot"], 2)
    missing = [entry["id"] for entry in entries if entry["id"] not in metrics]
    if missing:
        print(
            "  aviso: sin medidas del navegador "
            + ", ".join(missing)
            + " (se usa el alto estimado)"
        )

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
            "rotation": entry["rotation"],
            "content": entry["content"],
            "author": entry["author"],
        }
        if entry["runs"]:
            item["runs"] = entry["runs"]
        if entry["lineHeight"] != CATEGORIES[entry["category"]]["lineHeight"]:
            item["lineHeight"] = entry["lineHeight"]
        if entry["lyrics"]:
            item["lines"] = entry["verse_lines"] or readable_lines(entry["content_raw"])
        texts.append(item)

    payload = {"design": design, "categories": CATEGORIES, "texts": texts}
    if ZONE_FONTS:
        payload["zoneFonts"] = ZONE_FONTS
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
    issues = overlaps(entries, metrics)
    if issues:
        print("  solapamientos estimados:")
        for a, b, dx, dy in issues:
            print(f"    {a} / {b}  ({dx}×{dy} px)")
    else:
        print("  sin solapamientos estimados")
    with_bold = [e["id"] for e in entries if any(r.get("b") for r in e["runs"])]
    with_underline = [e["id"] for e in entries if any(r.get("u") for r in e["runs"])]
    print(f"  negritas del Excel en {len(with_bold)} textos: {' '.join(with_bold)}")
    print(
        f"  subrayados del Excel en {len(with_underline)} textos: "
        f"{' '.join(with_underline)}"
    )


if __name__ == "__main__":
    main()
