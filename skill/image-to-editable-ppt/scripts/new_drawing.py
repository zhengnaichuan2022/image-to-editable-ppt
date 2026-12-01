"""Create a self-contained editable-PPT drawing project; no pip packages needed."""
from __future__ import annotations

import argparse
import shutil
from pathlib import Path

TEMPLATE = '''"""Replace the example layout with a drawing of the user's reference image."""
from pathlib import Path
from native_ppt import Canvas, save_pptx
from native_charts import chart, waveform
from native_heatmaps import heatmap, colorbar

ROOT = Path(__file__).resolve().parent
WIDTH, HEIGHT = {width}, {height}
TITLE = {title!r}


def build_main():
    # This initial layout is a working API example, not a reconstruction.
    c = Canvas(WIDTH, HEIGHT, TITLE)
    sx, sy = WIDTH / 1600, HEIGHT / 900
    demo = Canvas(1600, 900, TITLE)
    with demo.group("Replace this example with the reference layout"):
        demo.text("Example heading", TITLE, 60, 28, 1480, 62,
                  size=32, bold=True, font="Arial")
        with demo.group("Spectrum example"):
            demo.rect("Spectrum panel", 60, 135, 670, 380,
                      fill="F5FAFF", stroke="8AB6D6", radius=12)
            demo.text("Spectrum heading", "Editable heatmap", 85, 150,
                      620, 45, size=26, bold=True)
            heatmap(demo, "Spectrum cells", 90, 215, 560, 265,
                    cols=40, rows=24, seed=3)
            colorbar(demo, "Native gradient scale", 675, 215, 15, 265,
                     vertical=True)
        demo.line("Example flow", 752, 330, 838, 330,
                  color="141920", width=2, arrow=True)
        with demo.group("Plot example"):
            demo.rect("Plot panel", 865, 135, 670, 380,
                      fill="F5FAFF", stroke="8AB6D6", radius=12)
            demo.text("Plot heading", "Editable curve", 885, 150,
                      630, 45, size=26, bold=True)
            chart(demo, "Curve", 910, 220, 570, 245, kind="rt60")
        with demo.group("Waveform example"):
            demo.text("Waveform heading", "Editable waveform", 90, 570,
                      1420, 45, size=25, bold=True)
            waveform(demo, "Waveform", 95, 645, 1405, 100, seed=7)
    scale = min(sx, sy)
    c.transformed_group(demo.shapes[0], (WIDTH-1600*scale)/2,
                        (HEIGHT-900*scale)/2, scale)
    return c


if __name__ == "__main__":
    path = save_pptx([build_main()], ROOT / "editable.pptx")
    print(path)
'''


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, required=True, help="Drawing project directory")
    parser.add_argument("--width", type=float, default=1600)
    parser.add_argument("--height", type=float, default=900)
    parser.add_argument("--title", default="Editable reconstruction")
    args = parser.parse_args()
    if not (100 <= args.width <= 5600 and 100 <= args.height <= 5600):
        parser.error("Width and height must be 100..5600 design pixels")
    source = Path(__file__).resolve().parent
    names = ["native_ppt.py", "native_charts.py", "native_heatmaps.py"]
    output = args.output.resolve()
    collisions = [output / name for name in [*names, "draw.py"] if (output / name).exists()]
    if collisions:
        parser.error("Refusing to overwrite: " + ", ".join(str(p) for p in collisions))
    missing = [name for name in names if not (source / name).is_file()]
    if missing:
        parser.error("Skill package is missing: " + ", ".join(missing))
    output.mkdir(parents=True, exist_ok=True)
    for name in names:
        shutil.copy2(source / name, output / name)
    (output / "draw.py").write_text(TEMPLATE.format(width=args.width, height=args.height, title=args.title), encoding="utf-8")
    print(f"Created example project: {output}")
    print("Replace build_main() with the reference drawing, then run draw.py.")


if __name__ == "__main__":
    main()
