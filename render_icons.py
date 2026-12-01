"""Render the Hive icon set (Lucide, stroke 1.5) to PNG in three colours. Names follow the Brand guidelines page in Figma."""
import os, re, fitz
GROUPS = {
 "Streaming & video": "radio video circle-play pause circle-stop rotate-ccw monitor-play clapperboard",
 "Network & delivery": "network git-fork server cloud wifi share-2 gauge globe",
 "Sense & analytics": "chart-no-axes-combined chart-line chart-no-axes-column-increasing layout-dashboard eye chart-spline chart-pie monitor-check",
 "Focus & operations": "target workflow calendar-days timer settings search bell triangle-alert",
 "Security & reliability": "shield shield-check lock-keyhole user-round-check fingerprint shield-half circle-check file-lock-2",
 "People & communication": "user-round users-round users building-2 headset message-circle mail presentation",
 "Integrations & resources": "webhook plug link puzzle git-branch file-text download upload",
 "Navigation & actions": "arrow-right arrow-left chevron-down chevron-up check x menu list-filter",
 "Also used in the deck": "sliders-horizontal activity chart-column",
}
COLOURS = {"teal": "#1A6872", "dark": "#1B1A19", "white": "#FFFFFF"}
SRC = os.path.join(os.path.dirname(__file__), "node_modules/lucide-static/icons")
OUT = os.path.join(os.path.dirname(__file__), "assets/icons")
if __name__ == "__main__":
    n = 0
    for names in GROUPS.values():
        for name in names.split():
            svg = open(os.path.join(SRC, name + ".svg")).read()
            svg = re.sub(r'stroke-width="[\d.]+"', 'stroke-width="1.5"', svg)
            svg = re.sub(r'width="24"', 'width="192"', svg, 1); svg = re.sub(r'height="24"', 'height="192"', svg, 1)
            for cname, c in COLOURS.items():
                doc = fitz.open(stream=svg.replace("currentColor", c).encode(), filetype="svg")
                doc[0].get_pixmap(alpha=True).save(os.path.join(OUT, f"{name}-{cname}.png")); n += 1
    print(n, "icons rendered")
