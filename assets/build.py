"""Builds the README images: hero.svg, card-*.svg, code-*.svg, chip-*.svg and link-*.svg.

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
from functools import lru_cache
from html import escape
from pathlib import Path

import uharfbuzz as hb
from fontTools.pens.svgPathPen import SVGPathPen
from fontTools.pens.transformPen import TransformPen

# ---------------------------------------------------------------- content

NAME = ("Stebin", "George")
ROLE = "D&A Associate Engineer at BAT"
FOCUS = "Power Platform, scripting and applied AI"  # shown when animation is off

# hero line that types itself: "I build ..."
TYPED = [
    "Power Apps that replace spreadsheets",
    "flows that take over manual work",
    "scripts where connectors run out",
    "AI agents on company knowledge",
]

# hero flow: label, icon, tile colour, icon colour
FLOW = [
    ("App", "powerapps", "#8E3A8E", "#FFFFFF"),
    ("Flow", "powerautomate", "#0066FF", "#FFFFFF"),
    ("Script", "@terminal", "#F1F3EE", "#17191D"),
    ("Agent", "@agent", "#0F7C74", "#FFFFFF"),
    ("Report", "powerbi", "#F2C811", "#17191D"),
]

# file name: label, icon, tile colour, icon colour, description
CARDS = {
    "power-apps": ("Power Apps", "powerapps", "#8E3A8E", "#FFFFFF",
                   "Canvas and model-driven apps that replace shared spreadsheets, paper forms and email requests."),
    "power-automate": ("Power Automate", "powerautomate", "#0066FF", "#FFFFFF",
                       "Approvals, alerts and data syncs in the cloud, plus desktop flows for systems with no API."),
    "power-bi": ("Power BI", "powerbi", "#F2C811", "#17191D",
                 "Data models and reports that show what the apps and flows are collecting."),
    "copilot-studio": ("Copilot Studio", "@agent", "#0F7C74", "#FFFFFF",
                       "Agents that answer questions from company content and hand actions over to a flow."),
    "dataverse": ("Dataverse", "dataverse", "#0A7A3B", "#FFFFFF",
                  "Tables, relationships and security roles behind the apps and flows."),
    "power-pages": ("Power Pages", "powerpages", "#4B3FA8", "#FFFFFF",
                    "Web pages and forms on top of Dataverse for people who don't use the app."),
}

# file name: label, icon, icon colour, what I use it for, four lines of code
CODE = {
    "power-fx": ("Power Fx", "powerfx", "#D58BD9", "App logic and validation", [
        'If(IsBlank(txtTitle.Text),',
        '  Notify("Add a title", NotificationType.Error),',
        '  Patch(Requests, Defaults(Requests),',
        '        {Title: txtTitle.Text, Status: "New"}))',
    ]),
    "office-scripts": ("Office Scripts", "microsoftexcel", "#33C481", "Excel steps a flow can run", [
        'function main(workbook: ExcelScript.Workbook) {',
        '  const orders = workbook.getTable("Orders");',
        '  return orders.getRowCount();',
        '}',
    ]),
    "powershell": ("PowerShell", "powershell", "#5EA0FF", "SharePoint and Microsoft 365 admin", [
        'Connect-PnPOnline -Url $site -Interactive',
        'Get-PnPListItem -List "Requests" -PageSize 500 |',
        '  Where-Object { $_["Status"] -eq "Closed" } |',
        '  ForEach-Object { $_.FieldValues.Title }',
    ]),
    "python": ("Python", "python", "#FFD43B", "APIs, scraping and data cleaning", [
        'df = pd.read_excel("orders.xlsx")',
        'late = df[df["due"] < pd.Timestamp.today()]',
        'late.to_csv("late_orders.csv", index=False)',
        'print(f"{len(late)} late orders")',
    ]),
    "dax": ("DAX", "powerbi", "#F2C811", "Measures for Power BI", [
        'Late % =',
        'DIVIDE(',
        '  CALCULATE([Orders], Orders[Status] = "Late"),',
        '  [Orders])',
    ]),
    "sql": ("SQL", "@database", "#8FB8E8", "Queries behind apps and reports", [
        'SELECT status, COUNT(*) AS requests',
        'FROM dbo.Requests',
        'GROUP BY status',
        'ORDER BY requests DESC;',
    ]),
}
KEYWORDS = {"function", "const", "return", "SELECT", "FROM", "GROUP", "ORDER", "BY", "AS", "DESC"}

# file name: label, icon (None for text only), icon colour
CHIPS = {
    # Microsoft AI
    "foundry": ("Microsoft Foundry", "microsoftazure", "#4DA3FF"),
    "copilot-studio": ("Copilot Studio", "@agent", "#3CC8BB"),
    # agents and retrieval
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
CHIP, WHITE, GREY, SOFT = "#22252B", "#F1F3EE", "#A9AFB8", "#C6CBD2"
LIME, VIOLET, TEAL = "#C6F135", "#B9A5FF", "#6FD8C4"

# ---------------------------------------------------------------- sources

HERE = Path(__file__).resolve().parent
CACHE = Path(tempfile.gettempdir()) / "readme-asset-cache"
FONT_BASE = "https://raw.githubusercontent.com/google/fonts/main/ofl/"
FONTS = {
    "syne.ttf": FONT_BASE + "syne/Syne%5Bwght%5D.ttf",
    "inter.ttf": FONT_BASE + "inter/Inter%5Bopsz,wght%5D.ttf",
    "mono.ttf": FONT_BASE + "jetbrainsmono/JetBrainsMono%5Bwght%5D.ttf",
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
    names = {row[1] for group in (CARDS, CODE, CHIPS, LINKS) for row in group.values()}
    names |= {row[1] for row in FLOW}
    jobs = dict(FONTS)
    for icon in names:
        if icon and not icon.startswith("@"):
            version = "11" if icon in V11 else "latest"
            jobs[icon + ".svg"] = f"https://cdn.jsdelivr.net/npm/simple-icons@{version}/icons/{icon}.svg"
    with ThreadPoolExecutor(8) as pool:
        list(pool.map(lambda job: fetch(*job), jobs.items()))


# ---------------------------------------------------------------- drawing

@lru_cache(None)
def face(font):
    return hb.Face(hb.Blob.from_file_path(str(CACHE / f"{font}.ttf")))


def shape(value, size, weight, font):
    """Returns the shaped glyphs and the x position after each one, in pixels."""
    hb_font = hb.Font(face(font))
    hb_font.set_variations({"wght": weight})
    buffer = hb.Buffer()
    buffer.add_str(value)
    buffer.guess_segment_properties()
    hb.shape(hb_font, buffer)
    scale, cursor, glyphs, stops = size / face(font).upem, 0, [], [0.0]
    for info, pos in zip(buffer.glyph_infos, buffer.glyph_positions):
        glyphs.append((info.codepoint, (cursor + pos.x_offset) * scale))
        cursor += pos.x_advance
        stops.append(cursor * scale)
    return hb_font, glyphs, stops, scale


def text(value, x, y, size, weight, colour, font="inter"):
    """Returns (svg path, width) for one line of text with its baseline at y."""
    hb_font, glyphs, stops, scale = shape(value, size, weight, font)
    pen = SVGPathPen(None, ntos=lambda n: f"{n:.2f}".rstrip("0").rstrip("."))
    for glyph, offset in glyphs:
        hb_font.draw_glyph_with_pen(glyph, TransformPen(pen, (scale, 0, 0, -scale, x + offset, y)))
    return f'<path fill="{colour}" d="{pen.getCommands()}"/>', stops[-1]


def wrap(value, size, weight, limit):
    lines, line = [], ""
    for word in value.split():
        longer = f"{line} {word}".strip()
        if line and shape(longer, size, weight, "inter")[2][-1] > limit:
            lines.append(line)
            line = word
        else:
            line = longer
    return lines + [line]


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


def panel(width, height):
    return (f'<rect x=".5" y=".5" width="{width - 1}" height="{height - 1}" rx="12" '
            f'fill="{CHARCOAL}" stroke="{LINE}"/>')


def pill(name, label, glyph, fill, ink, glyph_ink, stroke=None, height=34):
    start = 36 if glyph else 13
    path, width = text(label, start, height / 2 + 5, 14, 600, ink)
    total = round(start + width + 13)
    edge = f' stroke="{stroke}"' if stroke else ""
    body = f'<rect x=".5" y=".5" width="{total - 1}" height="{height - 1}" rx="8" fill="{fill}"{edge}/>'
    if glyph:
        body += icon(glyph, 13, height / 2 - 8, 16, glyph_ink)
    save(name, total, height, label, body + path)


def cards():
    """Power Platform cards: three to a row on a desktop, one to a row on a phone."""
    width, size = 268, 13.5
    wrapped = {key: wrap(row[4], size, 450, width - 36) for key, row in CARDS.items()}
    height = 84 + 19 * max(len(lines) for lines in wrapped.values())
    for key, (label, glyph, fill, ink, description) in CARDS.items():
        body = panel(width, height)
        body += f'<rect x="18" y="18" width="40" height="40" rx="10" fill="{fill}"/>' + icon(glyph, 27, 27, 22, ink)
        body += text(label, 70, 44, 17, 650, WHITE)[0]
        for row, line in enumerate(wrapped[key]):
            body += text(line, 18, 86 + 19 * row, size, 450, SOFT)[0]
        save(f"card-{key}.svg", width, height, f"{label}: {description}", body)


def code_line(line, x, y, size=12.5):
    """Colours one line of code: strings, keywords and function names."""
    step = shape("0", size, 450, "mono")[2][-1]
    out, column = "", 0
    for match in re.finditer(r'"[^"]*"|[A-Za-z_]\w*(?:-[A-Za-z]\w*)*|\s+|.', line):
        token = match.group()
        if token.startswith('"'):
            colour = TEAL
        elif token in KEYWORDS:
            colour = VIOLET
        elif "-" in token[1:] or line[match.end():match.end() + 1] == "(":
            colour = LIME
        else:
            colour = "#D7DBE0"
        if token.strip():
            out += text(token, x + column * step, y, size, 450, colour, "mono")[0]
        column += len(token)
    return out


def code_cards():
    """Script cards: two to a row on a desktop, one to a row on a phone."""
    width, height = 404, 152
    for key, (label, glyph, colour, use, lines) in CODE.items():
        assert len(lines) == 4 and max(map(len, lines)) <= 48, key
        body = panel(width, height) + icon(glyph, 18, 14, 18, colour)
        body += text(label, 46, 28, 15, 650, WHITE)[0]
        use_width = shape(use, 12.5, 450, "inter")[2][-1]
        body += text(use, width - 18 - use_width, 28, 12.5, 450, GREY)[0]
        body += f'<path d="M1 46.5H{width - 1}" stroke="{LINE}"/>'
        for row, line in enumerate(lines):
            body += code_line(line, 18, 71 + 20 * row)
        save(f"code-{key}.svg", width, height, f"{label}: {use}", body)


def typed_line(x, y, size, limit):
    """'I build ...' where the ending types itself, holds, and is deleted."""
    prefix, prefix_width = text("I build ", x, y, size, 450, GREY)
    start, slot = x + prefix_width, 4.0
    total, caret, parts = slot * len(TYPED), [(0.0, 0.0)], [prefix]
    for index, phrase in enumerate(TYPED):
        path, width = text(phrase, start, y, size, 600, LIME)
        assert start + width < limit, phrase
        stops = shape(phrase, size, 600, "inter")[2]
        count, begin = len(stops) - 1, index * slot
        events = [(begin + 1.3 * k / count, stops[k]) for k in range(1, count + 1)]
        events += [(begin + 3.2 + 0.5 * (count - k) / count, stops[k]) for k in range(count - 1, -1, -1)]
        caret += events
        times = ";".join(f"{t / total:.4f}" for t, _ in [(0, 0)] + events)
        values = ";".join(f"{w + 1:.1f}" for _, w in [(0, -1)] + events)
        parts.append(
            f'<clipPath id="type{index}"><rect x="{start - 1:.1f}" y="{y - size}" height="{size * 1.5}" width="0">'
            f'<animate attributeName="width" calcMode="discrete" dur="{total}s" repeatCount="indefinite" '
            f'keyTimes="{times}" values="{values}"/></rect></clipPath><g clip-path="url(#type{index})">{path}</g>')
    times = ";".join(f"{t / total:.4f}" for t, _ in caret)
    values = ";".join(f"{start + w + 3:.1f}" for _, w in caret)
    parts.append(
        f'<rect class="caret" x="{start + 3:.1f}" y="{y - size * 0.82:.1f}" width="2.5" height="{size}" fill="{LIME}">'
        f'<animate attributeName="x" calcMode="discrete" dur="{total}s" repeatCount="indefinite" '
        f'keyTimes="{times}" values="{values}"/></rect>')
    return "".join(parts)


def hero():
    width, height, split = 880, 420, 566
    left, node, gap, top = 44, 54, 45, 306
    parts = [
        f'<defs><clipPath id="card"><rect width="{width}" height="{height}" rx="18"/></clipPath>'
        f'<pattern id="grid" width="22" height="22" patternUnits="userSpaceOnUse">'
        f'<circle cx="2" cy="2" r="1.1" fill="#2C3037"/></pattern></defs>'
        "<style>.pulse{stroke-dasharray:46 900;animation:run 5s linear infinite}"
        "@keyframes run{from{stroke-dashoffset:46}to{stroke-dashoffset:-560}}"
        ".caret{animation:blink 1s steps(1) infinite}@keyframes blink{50%{opacity:0}}.still{display:none}"
        "@media (prefers-reduced-motion:reduce){.pulse{animation:none;opacity:0}"
        ".typed{display:none}.still{display:inline}}</style>"
        f'<g clip-path="url(#card)"><rect width="{width}" height="{height}" fill="{CHARCOAL}"/>'
        f'<rect width="{split}" height="{height}" fill="url(#grid)"/>'
        f'<rect x="{split}" width="{width - split}" height="{height}" fill="{LIME}"/>'
    ]
    parts.append(text(NAME[0], left - 3, 98, 80, 800, WHITE, "syne")[0])
    parts.append(text(NAME[1], left - 3, 174, 80, 800, WHITE, "syne")[0])
    parts.append(text(ROLE, left, 234, 27, 650, WHITE)[0])
    parts.append(f'<g class="typed">{typed_line(left, 270, 21, 548)}</g>')
    parts.append(f'<g class="still">{text(FOCUS, left, 270, 21, 450, GREY)[0]}</g>')

    middle = top + node / 2
    line = f'M{left + node / 2} {middle}H{split}'
    parts.append(f'<path d="{line}" stroke="{LINE}" stroke-width="3" fill="none"/>')
    parts.append(f'<path class="pulse" d="{line}" stroke="{LIME}" stroke-width="3" fill="none"/>')
    for index, (label, glyph, fill, ink) in enumerate(FLOW):
        x = left + index * (node + gap)
        parts.append(f'<rect x="{x}" y="{top}" width="{node}" height="{node}" rx="12" fill="{fill}"/>')
        parts.append(icon(glyph, x + 14, top + 14, 26, ink))
        label_width = shape(label, 16, 550, "inter")[2][-1]
        parts.append(text(label, x + (node - label_width) / 2, top + node + 26, 16, 550, GREY)[0])

    photo = base64.b64encode((HERE / "avatar.webp").read_bytes()).decode()
    parts.append(f'<image x="528" y="14" width="392" height="490" href="data:image/webp;base64,{photo}"/></g>')
    save("hero.svg", width, height, f"{' '.join(NAME)}, {ROLE}", "".join(parts))


if __name__ == "__main__":
    fetch_all()
    for old in HERE.glob("*.svg"):  # every svg here is generated by this script
        old.unlink()
    hero()
    cards()
    code_cards()
    for key, (label, glyph, colour) in CHIPS.items():
        pill(f"chip-{key}.svg", label, glyph, CHIP, WHITE, colour, LINE)
    for key, (label, glyph) in LINKS.items():
        pill(f"link-{key}.svg", label, glyph, LIME, CHARCOAL, CHARCOAL, height=38)
    print(f"Built {len(list(HERE.glob('*.svg')))} images in {HERE}")
