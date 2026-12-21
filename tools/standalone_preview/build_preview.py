#!/usr/bin/env python3
"""
Build MenuVisualizer's page as one standalone HTML file (no server, no install).

    .venv\\Scripts\\python.exe tools\\standalone_preview\\build_preview.py --out <path>\\menu-viewer.html

Inlines templates/index.html, static/css/styles.css, static/js/tree.js and the app icon,
and puts preview_shim.js (an in-page stand-in for the Flask API and the audit engine)
in front of tree.js. The result is the viewer the menu-ai-converter skill ships as
viewer/menu-viewer.html; its render_preview scripts fill the __MENU_JSON__ placeholder
with a menu. Rebuild and copy it to the skill whenever the UI or the audit rules change.
"""
import argparse
import base64
import pathlib
import re
import sys

ROOT = pathlib.Path(__file__).resolve().parents[2]
APP = ROOT / "src" / "menu_visualizer" / "app"
HERE = pathlib.Path(__file__).resolve().parent
PLACEHOLDER = "__MENU_JSON__"


def read(path: pathlib.Path) -> str:
    return path.read_text(encoding="utf-8")


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[1])
    ap.add_argument("--out", required=True, help="output .html file")
    args = ap.parse_args()

    version_src = read(ROOT / "src" / "menu_visualizer" / "core" / "version.py")
    version = re.search(r'__version__\s*=\s*["\']([^"\']+)', version_src).group(1)

    html = read(APP / "templates" / "index.html")
    css = read(APP / "static" / "css" / "styles.css")
    js = read(APP / "static" / "js" / "tree.js")
    shim = read(HERE / "preview_shim.js").replace("__MV_VERSION__", version)
    icon = base64.b64encode((APP / "static" / "img" / "app_icon.png").read_bytes()).decode("ascii")

    for name, text in (("tree.js", js), ("preview_shim.js", shim)):
        if re.search(r"</script|<!--", text, re.IGNORECASE):
            print(f"{name} contains '</script' or '<!--', which would break inlining.", file=sys.stderr)
            return 1

    swaps = [
        ("{{ url_for('static', filename='img/app_icon.png') }}", f"data:image/png;base64,{icon}"),
        ('<link rel="stylesheet" href="{{ url_for(\'static\', filename=\'css/styles.css\') }}">', f"<style>\n{css}\n</style>"),
        ("{{ version or '1.0.1' }}", version),
        ("<title>POS Menu Visualizer & Audit Tool</title>", "<title>POS Menu Visualizer · Preview</title>"),
        (
            "<script src=\"{{ url_for('static', filename='js/tree.js') }}\"></script>",
            f'<script id="menu-preview-data" type="application/json">{PLACEHOLDER}</script>\n'
            f"  <script>\n{shim}\n</script>\n"
            f"  <script>\n{js}\n</script>",
        ),
    ]
    for old, new in swaps:
        if html.count(old) != 1:
            print(f"index.html changed: expected exactly one of {old[:70]!r}", file=sys.stderr)
            return 1
        # Plain str.replace: the CSS and JS are inserted as-is.
        html = html.replace(old, new)

    if "{{" in html or "{%" in html:
        print("index.html still has template tags the build does not handle.", file=sys.stderr)
        return 1
    if html.count(PLACEHOLDER) != 1:
        print(f"Expected exactly one {PLACEHOLDER} in the output.", file=sys.stderr)
        return 1

    header = (
        "<!DOCTYPE html>\n<!--\n"
        f"  POS Menu Visualizer v{version}: standalone preview, built from MenuVisualizer by\n"
        "  tools/standalone_preview/build_preview.py. Do not edit by hand; rebuild instead.\n"
        "  The menu-ai-converter skill's render_preview scripts embed a menu JSON at the data\n"
        "  placeholder. Opened as-is, use Import to load a menu tree JSON.\n-->\n"
    )
    html = header + html.replace("<!DOCTYPE html>", "", 1).lstrip()

    out = pathlib.Path(args.out).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(html, encoding="utf-8")
    print(f"Wrote {out} ({out.stat().st_size // 1024} KB, MenuVisualizer v{version})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
