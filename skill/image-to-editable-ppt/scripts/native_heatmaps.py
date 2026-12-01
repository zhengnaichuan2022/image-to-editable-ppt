"""Standard-library native PowerPoint heatmaps, colour bars, and direction orbs.

Pass ``native_ppt.Canvas(width, height, title)`` to these functions, then call
``native_ppt.save_pptx([canvas], output_path)`` to save the resulting slides.
All dimensions use the Canvas's design-pixel units.  The module imports no
presentation builder and has no filesystem side effects or external assets.
The fields are illustrative examples, not reconstructed experimental data.

Each heatmap cell is a native editable rectangle: cols * rows objects.  Begin
with 20-40 columns by 16-30 rows for small insets and 40-80 by 24-40 for enlarged
panels.  Raise resolution only after checking the rendered slide.  Many dense
maps and colour orbs on one slide can make selection and editing slow; split
enlarged components across additional slides instead.  Native gradients use one
rectangle; a direction orb uses 961 native shapes.
"""

from __future__ import annotations

import math
import random


JET = (
    "16004F", "230090", "1733BD", "0066D5", "009BD6",
    "08C8C3", "63DB83", "BEED54", "F9EF43", "FFC02B",
    "FF781A", "D9211C",
)
WARM = ("FFF45A", "FFDD34", "FFB321", "FF8A12", "EC5308", "D62A09")


def _validate_box(w, h):
    for label, value in (("width", w), ("height", h)):
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ValueError(f"{label} must be a positive finite number")
        if not math.isfinite(value) or value <= 0:
            raise ValueError(f"{label} must be a positive finite number")


def _validate_resolution(cols, rows):
    if any(isinstance(value, bool) or not isinstance(value, int) or value < 2
           for value in (cols, rows)):
        raise ValueError("cols and rows must be integers of at least 2")


def _clamp(value, low=0.0, high=1.0):
    return min(high, max(low, value))


def _rgb(hex_colour):
    return tuple(int(hex_colour[i:i + 2], 16) for i in (0, 2, 4))


def _colour(value, palette=JET):
    position = _clamp(value) * (len(palette) - 1)
    index = min(len(palette) - 2, int(position))
    weight = position - index
    first, second = _rgb(palette[index]), _rgb(palette[index + 1])
    return "".join(f"{round(a + weight * (b - a)):02X}" for a, b in zip(first, second))


def _edge(distance, thickness):
    return math.exp(-((distance / thickness) ** 2))


def _motion_value(u, v, noise, seed):
    # Curved wall/window edges imitate an equirectangular room difference map.
    # The warm chair-shaped cluster gives the field a local moving foreground.
    bowed_u = u + 0.025 * math.sin(v * 7.1 + seed * 0.17)
    background = 0.13 + 0.13 * noise
    grain = 0.046 * math.sin(107 * u + 71 * v) * math.sin(59 * v - 36 * u)
    wall_lines = max(
        _edge(bowed_u - edge, 0.009 + 0.002 * (edge > 0.5))
        for edge in (0.065, 0.18, 0.47, 0.59, 0.79, 0.94)
    ) * (0.35 + 0.65 * math.sin(math.pi * v) ** 2)
    ceiling = _edge(v - (0.18 + 0.09 * math.cos(5 * u)), 0.013)
    floor = _edge(v - (0.80 + 0.07 * math.sin(5.5 * u)), 0.012)
    lower_floor = _edge(v - (0.94 - 0.035 * math.cos(9 * u)), 0.009)
    window_side = max(_edge(u - 0.56, 0.009), _edge(u - 0.84, 0.009))
    window_side *= float(0.26 < v < 0.72)
    window_top = max(_edge(v - 0.27, 0.009), _edge(v - 0.70, 0.010))
    window_top *= float(0.56 < u < 0.84)
    window = max(window_side, window_top)
    chair_radius = math.sqrt(((u - 0.335 - 0.035 * math.sin(v * 14)) / 0.10) ** 2 + ((v - 0.73) / 0.21) ** 2)
    chair_edge = _edge(chair_radius - 0.72, 0.14)
    chair_seat = math.exp(-(((u - 0.32) / 0.045) ** 2 + ((v - 0.73) / 0.05) ** 2))
    chair_back = math.exp(-(((u - 0.36) / 0.035) ** 2 + ((v - 0.59) / 0.065) ** 2))
    chair_feet = _edge(v - (0.91 - 0.8 * (u - 0.28)), 0.014) * float(0.23 < u < 0.44)
    structure = 0.22 * max(wall_lines, ceiling, floor, lower_floor, window)
    foreground = max(0.57 * chair_edge, 0.77 * chair_seat, 0.69 * chair_back, 0.36 * chair_feet)
    return _clamp(background + grain + structure + foreground)


def heatmap(c, name, x, y, w, h, mode="spectrum", seed=1, cols=48, rows=30):
    """Draw one grouped editable rectangular-cell heatmap.

    Supported modes: spectrum (cool high frequencies, warm low frequencies),
    attenuated (dark residual spectrum), warm (yellow-orange field), gain
    (horizontal blue-cyan bands), motion (abstract panoramic difference field).
    The seed is numeric.  Use edge_heatmap() for room-contour difference maps.

    Budget is cols * rows native rectangles: small maps usually need 20-40 by
    16-30, enlarged maps 40-80 by 24-40.  Colours and cells remain editable.
    """
    if mode not in {"spectrum", "attenuated", "warm", "gain", "motion"}:
        raise ValueError(f"Unknown heatmap mode: {mode}")
    _validate_box(w, h)
    _validate_resolution(cols, rows)
    if isinstance(seed, bool) or not isinstance(seed, (int, float)) or not math.isfinite(seed):
        raise ValueError("seed must be a finite number")
    rng = random.Random(seed)
    vertical = [rng.random() for _ in range(cols)]
    horizontal = [rng.random() for _ in range(rows)]
    cw, ch = w / cols, h / rows
    # Small overlaps suppress seams while keeping the outer bounds unchanged.
    overlap = min(cw, ch) * 0.012
    with c.group(name):
        for row in range(rows):
            v = (row + 0.5) / rows
            for col in range(cols):
                u = (col + 0.5) / cols
                noise = rng.random()
                temporal = 0.5 + 0.5 * math.sin(17.0 * u + seed * 0.31)
                stripe = 0.5 + 0.5 * math.sin(46.0 * u + seed)
                if mode in {"spectrum", "attenuated"}:
                    low_frequency = 0.54 * v ** 1.75 + 0.13 * v
                    streaks = (vertical[col] - 0.5) * (0.10 + 0.13 * v)
                    harmonic = 0.038 * math.sin(62 * v + 3 * temporal)
                    pulse = 0.13 * stripe ** 7 * (0.25 + 0.75 * v)
                    value = 0.09 + low_frequency + streaks + harmonic + pulse + 0.095 * (noise - 0.5)
                    if mode == "attenuated":
                        value = 0.026 + value * (0.37 + 0.13 * temporal)
                        value += 0.040 * math.sin(79 * v) + 0.047 * (noise - 0.5)
                        value += 0.08 * v ** 9
                    colour = _colour(value)
                elif mode == "warm":
                    value = 0.20 + 0.62 * (1 - v) + 0.06 * math.sin(21 * u)
                    value += 0.10 * (vertical[col] - 0.5) + 0.065 * (noise - 0.5)
                    value += 0.022 * math.sin(49 * v)
                    colour = _colour(value, WARM)
                elif mode == "gain":
                    value = 0.17 + 0.32 * v + 0.21 * v ** 7
                    value += 0.115 * math.sin(84 * v + 0.3 * math.sin(10 * u))
                    value += 0.07 * (horizontal[row] - 0.5)
                    value += 0.065 * math.sin(28 * u + 10 * v) + 0.075 * (noise - 0.5)
                    colour = _colour(value)
                else:
                    colour = _colour(_motion_value(u, v, noise, seed))
                cell_w = cw + (overlap if col < cols - 1 else 0)
                cell_h = ch + (overlap if row < rows - 1 else 0)
                c.rect(f"{name} | row {row + 1:02d} col {col + 1:02d}",
                       x + col * cw, y + row * ch, cell_w, cell_h, fill=colour)


def orb(c, name, x, y, d, seed=1):
    """Draw a circular directional colour field using editable polar polygons.

    The fine outer polygon boundary follows the circle.  The blue base ellipse
    also prevents white hairlines between adjacent coloured mesh pieces.
    Budget: 960 native polygons plus one ellipse.  Keep only a few orbs per
    slide and place magnified editing copies on separate slides if needed.
    """
    _validate_box(d, d)
    if isinstance(seed, bool) or not isinstance(seed, (int, float)) or not math.isfinite(seed):
        raise ValueError("seed must be a finite number")
    rings, sectors = 15, 64
    centre_x, centre_y, radius = x + d / 2, y + d / 2, d / 2
    phase = (seed % 11 - 5) * 0.006

    def field(px, py):
        u, v = (px - x) / d, (py - y) / d
        # Broad overlapping directional lobes produce a genuinely 2-D field.
        # The upper rim is yellow-green, an orange lobe sits to the upper right,
        # the left middle is cyan-green, and blue-violet lobes occupy the base.
        uu = u + phase
        value = 0.75 - 0.50 * v
        value += 0.30 * math.exp(-(((uu - 0.82) / 0.28) ** 2 + ((v - 0.34) / 0.35) ** 2))
        value += 0.10 * math.exp(-(((uu - 0.18) / 0.23) ** 2 + ((v - 0.39) / 0.24) ** 2))
        value -= 0.20 * math.exp(-(((uu - 0.37) / 0.25) ** 2 + ((v - 0.70) / 0.25) ** 2))
        value -= 0.13 * math.exp(-(((uu - 0.55) / 0.28) ** 2 + ((v - 0.92) / 0.23) ** 2))
        value += 0.025 * math.sin(2.3 * math.pi * uu - 0.3) * math.sin(math.pi * v) ** 2
        return _colour(value)

    with c.group(name):
        c.ellipse(f"{name} | circular base", x, y, d, d, fill="1337B9")
        for ring in range(rings):
            inner_radius = max(0, radius * ring / rings - d * 0.0010)
            outer_radius = radius * (ring + 1) / rings
            for sector in range(sectors):
                start = 2 * math.pi * sector / sectors
                end = 2 * math.pi * (sector + 1) / sectors
                # Small angular overlap removes seams; no point exceeds the rim.
                delta = 0.0014
                aa, bb = start - delta, end + delta
                points = [
                    (centre_x + inner_radius * math.cos(aa), centre_y + inner_radius * math.sin(aa)),
                    (centre_x + outer_radius * math.cos(aa), centre_y + outer_radius * math.sin(aa)),
                    (centre_x + outer_radius * math.cos((aa + bb) / 2), centre_y + outer_radius * math.sin((aa + bb) / 2)),
                    (centre_x + outer_radius * math.cos(bb), centre_y + outer_radius * math.sin(bb)),
                    (centre_x + inner_radius * math.cos(bb), centre_y + inner_radius * math.sin(bb)),
                ]
                mid = (start + end) / 2
                rmid = (inner_radius + outer_radius) / 2
                colour = field(centre_x + rmid * math.cos(mid), centre_y + rmid * math.sin(mid))
                c.path(f"{name} | ring {ring + 1:02d} sector {sector + 1:02d}",
                       points, fill=colour, stroke=colour, width=d * 0.0013,
                       close=True)


def colorbar(c, name, x, y, w, h, kind="jet", vertical=False):
    """Draw one editable gradient rectangle, within a named group.

    Kinds: jet (rainbow), validity (grey), confidence (purple).  Horizontal jet
    runs cold to warm; vertical jet runs warm at the top to cold at the bottom.
    """
    _validate_box(w, h)
    palettes = {
        "jet": JET,
        "validity": ("868685", "B0B0AB", "D6D7D1", "F5F5F0"),
        "confidence": ("7E28DE", "AD6CEF", "D3AAF5", "F5EBFD"),
    }
    if kind not in palettes:
        raise ValueError(f"Unknown colorbar kind: {kind}")
    palette = tuple(reversed(palettes[kind])) if vertical else palettes[kind]
    stops = [(i / (len(palette) - 1), value) for i, value in enumerate(palette)]
    with c.group(name):
        c.rect(f"{name} | editable gradient", x, y, w, h,
               stroke="7C8794", width=0.45,
               gradient={"stops": stops, "angle": 90 if vertical else 0})


def _point_segment_distance(u, v, start, end):
    ax, ay = start
    bx, by = end
    dx, dy = bx - ax, by - ay
    length = dx * dx + dy * dy
    if length == 0:
        return math.hypot(u - ax, v - ay)
    t = max(0.0, min(1.0, ((u - ax) * dx + (v - ay) * dy) / length))
    return math.hypot(u - ax - t * dx, v - ay - t * dy)


def _edge_colour(value):
    palette = ("0C008F", "0C07A6", "0827BE", "0058DC", "0094E1",
               "00D5D2", "57E894", "C7F34C", "FFF34B")
    pos = max(0, min(0.999999, value)) * (len(palette) - 1)
    first = int(pos)
    amount = pos - first
    first_colour, second_colour = palette[first:first + 2]
    channels = []
    for offset in (0, 2, 4):
        low = int(first_colour[offset:offset + 2], 16)
        high = int(second_colour[offset:offset + 2], 16)
        channels.append(f"{round(low + (high - low) * amount):02X}")
    return "".join(channels)


# These normalized contours imitate a panoramic interior edge map.  Their
# geometry is shared by the raw and shift-compensated view, so compensation
# changes strength rather than inventing unrelated patterns.
_ROOM_EDGES = [
    [(0.00, .38), (.12, .42), (.25, .29), (.37, .36), (.50, .30),
     (.62, .25), (.76, .31), (.86, .40), (1.00, .45)],
    [(0.00, .78), (.13, .75), (.28, .85), (.42, .76), (.57, .78),
     (.69, .84), (.84, .80), (1.00, .84)],
    [(.02, .48), (.08, .46), (.08, .79), (.02, .81), (.02, .48)],
    [(.12, .48), (.18, .43), (.18, .73), (.12, .76), (.12, .48)],
    [(.22, .44), (.28, .41), (.28, .62), (.22, .64), (.22, .44)],
    [(.34, .46), (.40, .44), (.40, .71), (.34, .74), (.34, .46)],
    [(.44, .40), (.49, .38), (.49, .68), (.44, .70), (.44, .40)],
    [(.59, .40), (.66, .35), (.82, .39), (.87, .47), (.87, .79),
     (.80, .83), (.63, .77), (.59, .71), (.59, .40)],
    [(.62, .41), (.66, .39), (.66, .77)],
    [(.70, .39), (.70, .79)], [(.75, .40), (.75, .81)],
    [(.80, .43), (.80, .80)], [(.84, .46), (.84, .79)],
    [(.91, .43), (.96, .47), (.96, .79), (.91, .80), (.91, .43)],
    [(.04, .75), (.13, .66), (.27, .74), (.29, .87), (.17, .92),
     (.04, .83), (.04, .75)],
    [(.13, .66), (.13, .79), (.25, .84), (.27, .74)],
    [(.32, .78), (.41, .75), (.47, .80), (.43, .86), (.35, .87),
     (.32, .78)],
    [(.40, .85), (.40, .93)], [(.54, .78), (.60, .82), (.62, .92)],
    [(.21, .96), (.45, .90), (.75, .96), (.98, .91)],
]


def edge_heatmap(c, name, x, y, w, h, compensated=False, *,
                 cols=58, rows=26, seed=181):
    """Draw editable interior difference contours with a lower-right hotspot.

    Both instances share their room contour and texture layout.  Compensation
    reduces the strength and removes part of the weaker residual texture.
    Budget is cols * rows plus 23 native contour/background/frame shapes.
    Use 20-40 by 16-30 cells for small insets, 40-80 by 24-40 for large panels.
    The fixed normalized room contours are illustrative and fully editable.
    """
    _validate_box(w, h)
    _validate_resolution(cols, rows)
    if isinstance(seed, bool) or not isinstance(seed, (int, float)) or not math.isfinite(seed):
        raise ValueError("seed must be a finite number")
    randoms = random.Random(seed)
    scale = .83 if compensated else 1.0
    segments = [(a, b) for path in _ROOM_EDGES for a, b in zip(path, path[1:])]
    with c.group(name):
        c.rect(name + " deep blue background", x, y, w, h, fill="0B0098")
        for row in range(rows):
            v = (row + .5) / rows
            for col in range(cols):
                u = (col + .5) / cols
                noise = randoms.random()
                distance = min(_point_segment_distance(u, v, a, b)
                               for a, b in segments)
                edges = math.exp(-(distance / .012) ** 2)
                local = math.exp(-(((u - .79) / .16) ** 2 + ((v - .76) / .16) ** 2))
                floor_line = math.exp(-((v - (.85 - .07 * math.sin(u * 7))) / .025) ** 2)
                floor_line *= math.exp(-((u - .77) / .22) ** 2)
                window_bars = (.5 + .5 * math.sin(u * 160)) ** 5
                window_bars *= local
                value = .055 + .027 * noise
                value += scale * (.43 * edges + .33 * local + .34 * window_bars + .41 * floor_line)
                if compensated:
                    value -= .025 * noise
                colour = _edge_colour(value)
                cw, ch = w / cols, h / rows
                c.rect(f"{name} field r{row + 1:02d} c{col + 1:02d}",
                       x + col * cw, y + row * ch,
                       cw + (0.03 if col < cols - 1 else 0),
                       ch + (0.03 if row < rows - 1 else 0), fill=colour)
        # Thin vector contours preserve the recognizable interior at small size.
        for i, points in enumerate(_ROOM_EDGES):
            colour = "04AECB" if compensated else "00C9DB"
            if i in (7, 8, 9, 10, 11, 12):
                colour = "1DD5B8" if compensated else "50E4A1"
            c.path(f"{name} editable interior contour {i + 1}",
                   [(x + u * w, y + v * h) for u, v in points],
                   stroke=colour, width=.48 if compensated else .62)
        # A ceiling light is an ellipse-shaped contour, rather than a hot spot.
        ring = [(x + (.43 + .049 * math.cos(t * 2 * math.pi / 38)) * w,
                 y + (.24 + .034 * math.sin(t * 2 * math.pi / 38)) * h)
                for t in range(39)]
        c.path(name + " ceiling light outline", ring,
               stroke="07C3DB" if compensated else "00E0DC", width=.75)
        c.rect(name + " frame", x, y, w, h, stroke="686380", width=.7)



__all__ = ["heatmap", "orb", "colorbar", "edge_heatmap"]
