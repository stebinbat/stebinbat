"""Builds the README images: hero.svg, tile-*.svg, chip-*.svg and link-*.svg.

Text is converted to outlines, so the images look the same on every device.
Edit the lists below, then run from the repo root:

    pip install uharfbuzz fonttools
    python assets/build.py
"""

import base64
import re
import tempfile
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from html import escape
from pathlib import Path

import uharfbuzz as hb
from fontTools.pens.svgPathPen import SVGPathPen
from fontTools.pens.transformPen import TransformPen

# ---------------------------------------------------------------- content

NAME = ("Stebin", "George")
ROLE = "D&A Associate Engineer at BAT"
FOCUS = "Power Platform, scripting and applied AI"

# hero flow: label, icon, tile colour, icon colour
FLOW = [
    ("App", "powerapps", "#8E3A8E", "#FFFFFF"),
    ("Flow", "powerautomate", "#0066FF", "#FFFFFF"),
    ("Script", "@terminal", "#F1F3EE", "#17191D"),
    ("Agent", "@agent", "#0F7C74", "#FFFFFF"),
    ("Report", "powerbi", "#F2C811", "#17191D"),
]

# file name: label, icon, tile colour, text colour
TILES = {
    "power-apps": ("Power Apps", "powerapps", "#8E3A8E", "#FFFFFF"),
    "power-automate": ("Power Automate", "powerautomate", "#0066FF", "#FFFFFF"),
    "power-bi": ("Power BI", "powerbi", "#F2C811", "#17191D"),
    "copilot-studio": ("Copilot Studio", "@agent", "#0F7C74", "#FFFFFF"),
    "dataverse": ("Dataverse", "dataverse", "#0A7A3B", "#FFFFFF"),
    "power-pages": ("Power Pages", "powerpages", "#4B3FA8", "#FFFFFF"),
}

# file name: label, icon (None for text only), icon colour
CHIPS = {
    # scripts
    "power-fx": ("Power Fx", "powerfx", "#D58BD9"),
    "dax": ("DAX", "powerbi", "#F2C811"),
    "office-scripts": ("Office Scripts", "microsoftexcel", "#33C481"),
    "powershell": ("PowerShell", "powershell", "#5EA0FF"),
    "python": ("Python", "python", "#FFD43B"),
    "sql": ("SQL", "@database", "#8FB8E8"),
    # Microsoft AI
    "foundry": ("Microsoft Foundry", "microsoftazure", "#4DA3FF"),
    "copilot-studio": ("Copilot Studio", "@agent", "#3CC8BB"),
    # agents and orchestration
    "langchain": ("LangChain", "langchain", "#7FC8FF"),
    "langgraph": ("LangGraph", "langgraph", "#7FC8FF"),
    "langsmith": ("LangSmith", "langchain", "#7FC8FF"),
    "llamaindex": ("LlamaIndex", None, None),
    "mcp": ("MCP", "modelcontextprotocol", "#F1F3EE"),
    "pinecone": ("Pinecone", None, None),
    # local models
    "ollama": ("Ollama", "ollama", "#F1F3EE"),
    "lm-studio": ("LM Studio", "lmstudio", "#A99BFF"),
    "hugging-face": ("Hugging Face", "huggingface", "#FFD21E"),
    "unsloth": ("Unsloth", None, None),
    # model families
    "gpt": ("GPT", "openai", "#F1F3EE"),
    "claude": ("Claude", "claude", "#E58A6B"),
    "gemini": ("Gemini", "googlegemini", "#9DB8FF"),
    "llama": ("Llama", "meta", "#4C9BFF"),
    "qwen": ("Qwen", "qwen", "#A79BFF"),
    "deepseek": ("DeepSeek", "deepseek", "#7C93FF"),
    "mistral": ("Mistral", "mistralai", "#FF8A3D"),
    "phi": ("Phi", "microsoft", "#6CC4FF"),
    "gemma": ("Gemma", "google", "#8AB4F8"),
    # machine learning
    "pytorch": ("PyTorch", "pytorch", "#FF7A5C"),
    "tensorflow": ("TensorFlow", "tensorflow", "#FF9A3D"),
    "scikit-learn": ("scikit-learn", "scikitlearn", "#F7A64A"),
    "opencv": ("OpenCV", "opencv", "#8C8CFF"),
}

LINKS = {
    "portfolio": ("Portfolio", "@globe"),
    "linkedin": ("LinkedIn", "linkedin"),
    "email": ("Email", "@mail"),
    "hackerrank": ("HackerRank", "hackerrank"),
}

# ---------------------------------------------------------------- palette

CHARCOAL, LINE = "#17191D", "#3B4048"
CHIP, WHITE, GREY = "#22252B", "#F1F3EE", "#A9AFB8"
LIME = "#C6F135"

# ---------------------------------------------------------------- sources

HERE = Path(__file__).resolve().parent
CACHE = Path(tempfile.gettempdir()) / "readme-asset-cache"
FONT_BASE = "https://raw.githubusercontent.com/google/fonts/main/ofl/"
FONTS = {
    "syne.ttf": FONT_BASE + "syne/Syne%5Bwght%5D.ttf",
    "inter.ttf": FONT_BASE + "inter/Inter%5Bopsz,wght%5D.ttf",
}
# Simple Icons dropped the Microsoft, OpenAI and LinkedIn marks after v11.
V11 = {
    "powerapps", "powerautomate", "powerbi", "powerfx", "powerpages", "dataverse",
    "microsoft", "microsoftazure", "microsoftexcel", "powershell", "openai", "linkedin",
}

# Hand-drawn 24x24 glyphs for things Simple Icons does not cover.
GLYPHS = {
    "@terminal": '<path fill="none" stroke="{c}" stroke-width="2.6" stroke-linecap="round" '
                 'stroke-linejoin="round" d="M4 6l6 6-6 6M12.5 18.5H20"/>',
    "@agent": '<path fill="{c}" fill-rule="evenodd" d="M5 3h14a3 3 0 0 1 3 3v9a3 3 0 0 1-3 3h-7l-5 4v-4H5a3 3 '
              '0 0 1-3-3V6a3 3 0 0 1 3-3zm7 2.8l-1.3 3.4-3.4 1.3 3.4 1.3L12 15.2l1.3-3.4 3.4-1.3-3.4-1.3z"/>',
    "@database": '<g fill="none" stroke="{c}" stroke-width="2"><ellipse cx="12" cy="5.5" rx="8" ry="3"/>'
                 '<path d="M4 5.5v13c0 1.7 3.6 3 8 3s8-1.3 8-3v-13M4 12c0 1.7 3.6 3 8 3s8-1.3 8-3"/></g>',
    "@globe": '<g fill="none" stroke="{c}" stroke-width="2"><circle cx="12" cy="12" r="9.5"/>'
              '<path d="M2.5 12h19M12 2.5c5.5 5.5 5.5 13.5 0 19M12 2.5c-5.5 5.5-5.5 13.5 0 19"/></g>',
    "@mail": '<g fill="none" stroke="{c}" stroke-width="2" stroke-linejoin="round">'
             '<rect x="2" y="4.5" width="20" height="15" rx="2"/><path d="M2.5 6l9.5 7 9.5-7"/></g>',
}


def fetch(name, url):
    path = CACHE / name
    if not path.exists():
        with urllib.request.urlopen(url, timeout=60) as response:
            path.write_bytes(response.read())
    return path


def fetch_all():
    CACHE.mkdir(exist_ok=True)
    names = {row[1] for group in (TILES, CHIPS, LINKS) for row in group.values()}
    names |= {row[1] for row in FLOW}
    jobs = dict(FONTS)
    for icon in names:
        if icon and not icon.startswith("@"):
            version = "11" if icon in V11 else "latest"
            jobs[icon + ".svg"] = f"https://cdn.jsdelivr.net/npm/simple-icons@{version}/icons/{icon}.svg"
    with ThreadPoolExecutor(8) as pool:
        list(pool.map(lambda job: fetch(*job), jobs.items()))


# ---------------------------------------------------------------- drawing

def text(value, x, y, size, weight, colour, font="inter"):
    """Returns (svg path, width) for one line of text with its baseline at y."""
    face = hb.Face(hb.Blob.from_file_path(str(CACHE / f"{font}.ttf")))
    hb_font = hb.Font(face)
    hb_font.set_variations({"wght": weight})
    buffer = hb.Buffer()
    buffer.add_str(value)
    buffer.guess_segment_properties()
    hb.shape(hb_font, buffer)
    scale, cursor = size / face.upem, 0
    pen = SVGPathPen(None, ntos=lambda n: f"{n:.2f}".rstrip("0").rstrip("."))
    for info, pos in zip(buffer.glyph_infos, buffer.glyph_positions):
        offset = x + (cursor + pos.x_offset) * scale
        hb_font.draw_glyph_with_pen(info.codepoint, TransformPen(pen, (scale, 0, 0, -scale, offset, y)))
        cursor += pos.x_advance
    return f'<path fill="{colour}" d="{pen.getCommands()}"/>', cursor * scale


def icon(name, x, y, size, colour):
    if name.startswith("@"):
        body = GLYPHS[name].format(c=colour)
    else:
        source = (CACHE / f"{name}.svg").read_text(encoding="utf-8")
        body = "".join(f'<path fill="{colour}" d="{d}"/>' for d in re.findall(r'\sd="([^"]+)"', source))
    return f'<g transform="translate({x} {y}) scale({size / 24:.4f})">{body}</g>'


def save(name, width, height, title, body):
    (HERE / name).write_text(
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" '
        f'viewBox="0 0 {width} {height}" role="img"><title>{escape(title)}</title>{body}</svg>\n',
        encoding="utf-8", newline="\n")


def pill(name, label, glyph, fill, ink, glyph_ink, stroke=None, height=34):
    start = 36 if glyph else 13
    path, width = text(label, start, height / 2 + 5, 14, 600, ink)
    total = round(start + width + 13)
    edge = f' stroke="{stroke}"' if stroke else ""
    body = f'<rect x=".5" y=".5" width="{total - 1}" height="{height - 1}" rx="8" fill="{fill}"{edge}/>'
    if glyph:
        body += icon(glyph, 13, height / 2 - 8, 16, glyph_ink)
    save(name, total, height, label, body + path)


def tile(name, label, glyph, fill, ink):
    body = f'<rect width="216" height="60" rx="10" fill="{fill}"/>' + icon(glyph, 17, 17, 26, ink)
    save(name, 216, 60, label, body + text(label, 57, 36, 17.5, 650, ink)[0])


def hero():
    width, height, split = 880, 420, 566
    left, node, gap, top = 44, 54, 45, 304
    parts = [
        f'<defs><clipPath id="card"><rect width="{width}" height="{height}" rx="18"/></clipPath>'
        f'<pattern id="grid" width="22" height="22" patternUnits="userSpaceOnUse">'
        f'<circle cx="2" cy="2" r="1.1" fill="#2C3037"/></pattern></defs>'
        "<style>.pulse{stroke-dasharray:46 900;animation:run 5s linear infinite}"
        "@keyframes run{from{stroke-dashoffset:46}to{stroke-dashoffset:-560}}"
        "@media (prefers-reduced-motion:reduce){.pulse{animation:none;opacity:0}}</style>"
        f'<g clip-path="url(#card)"><rect width="{width}" height="{height}" fill="{CHARCOAL}"/>'
        f'<rect width="{split}" height="{height}" fill="url(#grid)"/>'
        f'<rect x="{split}" width="{width - split}" height="{height}" fill="{LIME}"/>'
    ]
    parts.append(text(NAME[0], left - 3, 98, 80, 800, WHITE, "syne")[0])
    parts.append(text(NAME[1], left - 3, 174, 80, 800, WHITE, "syne")[0])
    parts.append(text(ROLE, left, 236, 27, 650, WHITE)[0])
    parts.append(text(FOCUS, left, 266, 19, 450, GREY)[0])

    middle = top + node / 2
    line = f'M{left + node / 2} {middle}H{split}'
    parts.append(f'<path d="{line}" stroke="{LINE}" stroke-width="3" fill="none"/>')
    parts.append(f'<path class="pulse" d="{line}" stroke="{LIME}" stroke-width="3" fill="none"/>')
    for index, (label, glyph, fill, ink) in enumerate(FLOW):
        x = left + index * (node + gap)
        parts.append(f'<rect x="{x}" y="{top}" width="{node}" height="{node}" rx="12" fill="{fill}"/>')
        parts.append(icon(glyph, x + 14, top + 14, 26, ink))
        label_width = text(label, 0, 0, 16, 550, GREY)[1]
        parts.append(text(label, x + (node - label_width) / 2, top + node + 26, 16, 550, GREY)[0])

    photo = base64.b64encode((HERE / "avatar.webp").read_bytes()).decode()
    parts.append(f'<image x="528" y="14" width="392" height="490" href="data:image/webp;base64,{photo}"/></g>')
    save("hero.svg", width, height, f"{' '.join(NAME)}, {ROLE}", "".join(parts))


if __name__ == "__main__":
    fetch_all()
    hero()
    for key, row in TILES.items():
        tile(f"tile-{key}.svg", *row)
    for key, (label, glyph, colour) in CHIPS.items():
        pill(f"chip-{key}.svg", label, glyph, CHIP, WHITE, colour, LINE)
    for key, (label, glyph) in LINKS.items():
        pill(f"link-{key}.svg", label, glyph, LIME, CHARCOAL, CHARCOAL, height=38)
    print(f"Built {1 + len(TILES) + len(CHIPS) + len(LINKS)} images in {HERE}")
