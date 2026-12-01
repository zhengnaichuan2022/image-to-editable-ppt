"""Standard-library components for native editable PowerPoint illustrations.

Pass a ``native_ppt.Canvas(width, height, title)`` into each function, then save
the completed slides with ``native_ppt.save_pptx([canvas], output_path)``.
Coordinates, dimensions, and line widths use the Canvas's design-pixel units;
colours are six-digit RGB hex strings.  Importing this module has no side effects.

``chart`` draws bars or a single editable freeform curve; ``waveform`` draws one
filled freeform plus its zero line; ``room_scene`` draws a grouped illustrative
interior with 50 shapes.  These are visual examples, not measured data.
Chart curves contain 161-221 vertices and waveforms up to 1002 vertices.  Reuse
these grouped components at the intended slide size rather than rasterizing them.
"""
from __future__ import annotations

import math
import random


COLORS = {
    'rt60': '176BE4', 'diffuseness': '1672ED', 'drr': '248B28',
    'energy': 'E42B28', 'yaw': '006ADC', 'shift': 'E83030',
    'distance': '1374F1', 'uncertainty': 'E63436', 'motion': '329A29',
}


def _validate_box(w, h):
    for label, value in (("width", w), ("height", h)):
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ValueError(f"{label} must be a positive finite number")
        if not math.isfinite(value) or value <= 0:
            raise ValueError(f"{label} must be a positive finite number")


def _gauss(t, center, width):
    return math.exp(-0.5 * ((t - center) / width) ** 2)


def _interp(anchors, t):
    for (a, ya), (b, yb) in zip(anchors, anchors[1:]):
        if t <= b:
            f = max(0.0, min(1.0, (t - a) / (b - a)))
            f = f * f * (3 - 2 * f)
            return ya + (yb - ya) * f
    return anchors[-1][1]


def chart(c, name, x, y, w, h, kind='rt60', seed=1, axes=True, grid=False):
    """Draw a grouped illustrative chart; the rectangle excludes text labels.

    Kinds: rt60, diffuseness, drr, energy, yaw, shift, distance, uncertainty,
    motion.  Curves are one editable path, with an additional area shape for
    rt60/distance.  Diffuseness uses 51 editable bars.  Optional axes/grid add
    at most 12 native shapes.  The deterministic seed controls small variations.
    """
    _validate_box(w, h)
    if kind not in COLORS:
        raise ValueError(f'Unknown chart kind: {kind}')
    rng = random.Random(seed)
    color = COLORS[kind]
    with c.group(name):
        if grid:
            for i in range(1, 5):
                c.line(f'{name} horizontal grid {i}', x, y + i * h / 5,
                       x + w, y + i * h / 5, color='D8DDE4', width=0.35)
            for i in range(1, 6):
                c.line(f'{name} vertical grid {i}', x + i * w / 6, y,
                       x + i * w / 6, y + h, color='E1E5EA', width=0.35)
        if kind == 'diffuseness':
            # Distinct thin frequency bins, with the tallest bins on the left.
            heights = [0.28, .52, .38, .66, .43, .80, .47, 1., .59, .74,
                       .44, .87, .55, .68, .40, .61, .35, .70, .38, .50,
                       .30, .44, .24, .39, .21, .36, .19, .31, .16, .28,
                       .15, .25, .13, .21, .11, .19, .10, .16, .09, .14,
                       .08, .12, .07, .10, .055, .085, .05, .07, .04, .06,
                       .035]
            for i, z in enumerate(heights):
                bw = w / len(heights)
                bh = h * .94 * z
                c.rect(f'{name} editable frequency bin {i + 1}',
                       x + i * bw + bw * .16, y + h - bh,
                       max(.14, bw * .65), bh, fill=color)
        else:
            n = 220 if kind in ('drr', 'energy') else 160
            if kind in ('yaw', 'shift'):
                n = 200
            randoms = [rng.uniform(-1, 1) for _ in range(n + 1)]
            pts = []
            for i in range(n + 1):
                t = i / n
                jitter = randoms[i]
                if kind == 'rt60':
                    z = .70 * math.exp(-3.1 * t) + .10 * (1 - t)
                elif kind == 'drr':
                    envelope = .82 * math.exp(-2.45 * t)
                    spikes = .42 + .58 * abs(math.sin(2 * math.pi * 19.5 * t))
                    z = envelope * spikes + .035 * (1 - t) * jitter
                elif kind == 'energy':
                    base = .26 * math.exp(-1.5 * t)
                    spikes = .45 * math.exp(-2.3 * t) * abs(math.sin(math.pi * 29 * t)) ** 12
                    z = (base + spikes) * (1 - .85 * t) + .24 * math.exp(-t * 70)
                elif kind == 'yaw':
                    z = (.69 + .045 * math.sin(17 * math.pi * t)
                         + .038 * math.sin(41 * math.pi * t) + .015 * jitter
                         + .13 * _gauss(t, .39, .017)
                         - .33 * _gauss(t, .50, .024)
                         - .22 * _gauss(t, .70, .012)
                         - .63 * _gauss(t, .75, .016)
                         - .44 * _gauss(t, .81, .018)
                         + .20 * _gauss(t, .94, .022))
                elif kind == 'shift':
                    z = (_interp([(0, .88), (.12, .86), (.25, .80), (.39, .84),
                                  (.46, .92), (.54, .69), (.66, .66),
                                  (.80, .24), (.90, .08), (1, .16)], t)
                         + .018 * math.sin(15 * math.pi * t))
                elif kind == 'distance':
                    z = (.32 + .07 * math.sin(9 * math.pi * t)
                         + .055 * math.sin(41 * math.pi * t) + .055 * jitter
                         + .22 * _gauss(t, .11, .011)
                         + .24 * _gauss(t, .65, .018)
                         + .38 * _gauss(t, .70, .011)
                         - .15 * _gauss(t, .43, .035)
                         - .10 * _gauss(t, .78, .009))
                elif kind == 'uncertainty':
                    z = (.34 + .07 * math.sin(8 * math.pi * t)
                         + .07 * math.sin(31 * math.pi * t) + .06 * jitter
                         + .22 * _gauss(t, .12, .009)
                         + .22 * _gauss(t, .49, .012)
                         + .23 * _gauss(t, .62, .011)
                         - .14 * _gauss(t, .32, .045))
                else:  # motion: separated, sharp green peaks.
                    z = .10 + .035 * jitter
                    for j, amp in enumerate([.30, .48, .33, .56, .36, .42,
                                             .27, .20, .22, .40, .22, .24,
                                             .40, .31, .50, .48, .47, .84,
                                             .42, .34]):
                        center = .025 + j * .047
                        z += amp * _gauss(t, center, .0055)
                z = min(.985, max(.015, z))
                pts.append((x + w * t, y + h * (1 - z)))
            if kind in ('rt60', 'distance'):
                c.path(f'{name} editable area', [(x, y + h)] + pts + [(x + w, y + h)],
                       fill='D6E9FF' if kind == 'distance' else 'CEE1F9', close=True)
            c.path(f'{name} editable curve', pts, stroke=color,
                   width=max(.65, min(1.6, h * .018)))
        if axes:
            axis_w = max(.5, min(1.0, h / 90))
            c.line(f'{name} x axis', x, y + h, x + w, y + h,
                   color='202328', width=axis_w, arrow=kind in ('rt60', 'diffuseness', 'drr', 'energy'))
            c.line(f'{name} y axis', x, y + h, x, y,
                   color='202328', width=axis_w, arrow=kind in ('rt60', 'diffuseness', 'drr', 'energy'))
        elif grid:
            c.rect(f'{name} plot frame', x, y, w, h, stroke='A1A6AD', width=.45)


def waveform(c, name, x, y, w, h, color='1671E8', seed=1):
    """Draw an illustrative audio envelope as two grouped native shapes.

    The filled freeform contains 402-1002 vertices, plus one zero-level line.
    Both upper and lower envelopes stay within the supplied plot rectangle.
    """
    _validate_box(w, h)
    rng = random.Random(seed)
    n = max(200, min(500, round(w * 2.5)))
    top, bottom = [], []
    for i in range(n + 1):
        t = i / n
        envelope = (.14 + .32 * _gauss(t, .15, .065)
                    + .50 * _gauss(t, .40, .070)
                    + .40 * _gauss(t, .69, .070)
                    + .32 * _gauss(t, .84, .048))
        taper = min(1, t * 45, (1 - t) * 45)
        spike = .18 + .82 * abs(math.sin(2 * math.pi * (42 * t + .06 * math.sin(13 * t))))
        amp = min(.49, envelope * spike * rng.uniform(.65, 1.15) * taper)
        center = y + h / 2
        top.append((x + t * w, center - amp * h))
        bottom.append((x + t * w, center + min(.49, amp * rng.uniform(.75, 1.1)) * h))
    with c.group(name):
        c.path(f'{name} editable filled waveform', top + list(reversed(bottom)),
               fill=color, close=True)
        c.line(f'{name} zero level', x, y + h / 2, x + w, y + h / 2,
               color=color, width=.35)


def room_scene(c, name, x, y, w, h, person=False, variant=0):
    """Draw a grouped illustrative room using editable shapes and furniture.

    Fifty native shapes form the room, with 9 extra shapes for ``person``.
    Integer ``variant`` selects one of four small poses when a person is shown.
    This is an abstract substitute for an interior photo, not a traced image.
    """
    _validate_box(w, h)
    if isinstance(variant, bool) or not isinstance(variant, int):
        raise ValueError("variant must be an integer")
    def poly(label, points, fill, stroke=None, width=.3):
        c.path(name + ' ' + label, [(x + a * w, y + b * h) for a, b in points],
               fill=fill, stroke=stroke, width=width, close=True)

    def rect(label, a, b, ww, hh, fill, stroke=None, width=.3):
        c.rect(name + ' ' + label, x + a * w, y + b * h, ww * w, hh * h,
               fill=fill, stroke=stroke, width=width)

    def ellipse(label, a, b, ww, hh, fill, stroke=None):
        c.ellipse(name + ' ' + label, x + a * w, y + b * h, ww * w, hh * h,
                  fill=fill, stroke=stroke, width=.25)

    with c.group(name):
        rect('warm interior base', 0, 0, 1, 1, 'CFBDA1')
        poly('ceiling', [(0, 0), (1, 0), (1, .27), (.73, .19),
                         (.54, .19), (.20, .30), (0, .25)], 'D9CDB9')
        poly('left wall', [(0, .25), (.27, .29), (.29, .67), (0, .83)], 'B29B78')
        poly('rear wall', [(.27, .29), (.54, .19), (.73, .19), (.99, .27),
                           (1, .71), (.28, .72)], 'D5C3A6')
        poly('floor', [(0, .83), (.28, .66), (.72, .66), (1, .72),
                       (1, 1), (0, 1)], 'A38A62')
        poly('floor light', [(.35, .68), (.66, .66), (.87, 1), (.24, 1)], 'C3B494')
        # Broad back window, thin mullions and tall warm curtains.
        poly('window recess', [(.53, .29), (.82, .28), (.88, .34),
                              (.88, .72), (.54, .70)], 'EEEAE0')
        rect('window blue sky', .565, .33, .265, .34, 'D6E1E4')
        rect('window warm light', .59, .39, .20, .25, 'F1ECE0')
        for j in range(6):
            a = .55 + j * .055
            rect(f'curtain fold {j}', a, .31, .020, .40,
                 ['D1C9B4', 'E8E3D3', 'BEB9A7'][j % 3])
        for j in range(4):
            rect(f'window mullion {j}', .57 + j * .077, .33, .007, .36, '8D8A7C')
        rect('window sill', .54, .697, .35, .025, '8B775B')
        # Side doors and a small dark television.
        poly('left doorway', [(.022, .39), (.095, .38), (.10, .71), (.022, .74)], '51493D')
        poly('left doorway glass', [(.038, .42), (.082, .41), (.084, .65), (.038, .67)], 'E8DDD0')
        rect('television', .19, .40, .075, .16, '27292A')
        rect('television reflection', .20, .414, .055, .13, '57605C')
        rect('console', .17, .58, .12, .035, '5D4933')
        rect('cabinet', .91, .37, .07, .35, '8E6B40')
        rect('cabinet highlight', .92, .39, .045, .28, 'B58F58')
        # Ceiling spotlights and central lamp.
        for j, (a, b) in enumerate([(.17, .14), (.40, .10), (.76, .13)]):
            ellipse(f'ceiling light halo {j}', a - .018, b - .014, .037, .040, 'E4DEC9')
            ellipse(f'ceiling light {j}', a - .010, b - .005, .022, .020, 'FFFDF1')
        ellipse('central lamp warm halo', .32, .25, .12, .09, 'E8E0C9')
        ellipse('central lamp', .345, .265, .07, .05, 'FFFFF6')
        # Perspective rug and dark timber sofa.
        ellipse('rug shadow', .28, .79, .45, .15, '8D8068')
        ellipse('rug', .30, .78, .40, .13, 'D4C9AF')
        ellipse('rug center', .39, .815, .21, .06, 'A79A7A')
        poly('sofa shadow', [(.03, .76), (.27, .71), (.38, .83), (.20, .94), (.03, .88)], '65533D')
        poly('sofa back', [(.04, .65), (.18, .63), (.23, .75), (.11, .81), (.04, .77)], '705337')
        poly('sofa seat', [(.10, .77), (.25, .71), (.33, .78), (.20, .87)], 'B49059')
        poly('sofa cushion', [(.12, .75), (.22, .72), (.27, .77), (.18, .82)], 'CAB17A')
        poly('sofa arm', [(.035, .72), (.09, .72), (.14, .86), (.085, .87)], '62482D')
        poly('right chair', [(.88, .69), (.96, .67), (.99, .85), (.88, .87)], '6E4D2B')
        poly('right chair cushion', [(.89, .68), (.95, .68), (.97, .77), (.90, .79)], 'B48745')
        ellipse('table shadow', .44, .78, .13, .07, '75664D')
        rect('table leg', .493, .77, .012, .11, '5D4C35')
        ellipse('coffee table', .43, .74, .15, .07, '70583B')
        ellipse('coffee table top', .44, .737, .13, .05, 'B99D6E')
        if person:
            # Optional seated figure, with a small deterministic pose variation.
            shift = [-.012, .0, .014, .005][variant % 4]
            sx = .43 + shift
            ellipse('person shadow', sx - .04, .88, .27, .08, '554B3D')
            poly('person left leg', [(sx + .025, .77), (sx + .10, .79),
                                      (sx + .02, .94), (sx - .07, .94)], '252627')
            poly('person right leg', [(sx + .08, .76), (sx + .15, .76),
                                       (sx + .12, .94), (sx + .05, .95)], '303033')
            poly('person torso', [(sx + .015, .52), (sx + .13, .52),
                                  (sx + .16, .75), (sx + .04, .80),
                                  (sx - .008, .69)], 'A62B25')
            poly('person shoulder light', [(sx + .015, .52), (sx + .13, .52),
                                            (sx + .145, .59), (sx + .004, .60)], 'C13A30')
            ellipse('person head', sx + .043, .40, .085, .13, 'A47B59')
            ellipse('person hair', sx + .038, .391, .09, .077, '2C2825')
            poly('person left arm', [(sx + .01, .55), (sx - .03, .63),
                                      (sx + .005, .72), (sx + .035, .69),
                                      (sx + .015, .63), (sx + .04, .59)], 'A86445')
            poly('person right sleeve', [(sx + .115, .55), (sx + .16, .56),
                                         (sx + .19, .66), (sx + .15, .68)], '992B25')
        c.rect(name + ' editable frame', x, y, w, h, stroke='6C685F', width=.45)


__all__ = ["chart", "waveform", "room_scene", "COLORS"]
