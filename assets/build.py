"""Builds every image in the README: the hero, the section panels and the link buttons.

Each panel comes in two sizes: the normal one, and a "-narrow" one that phones get.
Text is converted to outlines, so the images look the same on every device.
Edit the content lists below, then run from the repo root:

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
EMAIL = "stebin_george@bat.com"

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

# label, icon, tile colour, text colour, description. The first two get the big tiles.
PLATFORM = [
    ("Power Apps", "powerapps", "#8E3A8E", "#FFFFFF",
     "Canvas and model-driven apps that replace shared spreadsheets, paper forms and email requests."),
    ("Power Automate", "powerautomate", "#0066FF", "#FFFFFF",
     "Approvals, alerts and data syncs, plus desktop flows for systems with no API."),
    ("Power BI", "powerbi", "#F2C811", "#17191D", "Models and reports on what the apps collect."),
    ("Copilot Studio", "@agent", "#0F7C74", "#FFFFFF", "Agents that answer from company content."),
    ("Dataverse", "dataverse", "#0A7A3B", "#FFFFFF", "Tables, relationships and security roles."),
    ("Power Pages", "powerpages", "#4B3FA8", "#FFFFFF", "Web forms for people outside the app."),
]

# label, icon, icon colour, what I use it for, five lines of code (48 characters at most)
CODE = [
    ("Power Fx", "powerfx", "#D58BD9", "App logic and validation", [
        '// Check the form, then save the request',
        'If(IsBlank(txtTitle.Text),',
        '  Notify("Add a title", NotificationType.Error),',
        '  Patch(Requests, Defaults(Requests),',
        '        {Title: txtTitle.Text, Status: "New"}))',
    ]),
    ("Office Scripts", "microsoftexcel", "#33C481", "Excel steps a flow can run", [
        '// Called from a flow; returns the row count',
        'function main(workbook: ExcelScript.Workbook) {',
        '  const orders = workbook.getTable("Orders");',
        '  return orders.getRowCount();',
        '}',
    ]),
    ("PowerShell", "powershell", "#5EA0FF", "SharePoint and Microsoft 365 admin", [
        '# List the titles of closed requests',
        'Connect-PnPOnline -Url $site -Interactive',
        'Get-PnPListItem -List "Requests" -PageSize 500 |',
        '  Where-Object { $_["Status"] -eq "Closed" } |',
        '  ForEach-Object { $_.FieldValues.Title }',
    ]),
    ("Python", "python", "#FFD43B", "APIs, scraping and data cleaning", [
        '# Export overdue orders from a workbook',
        'df = pd.read_excel("orders.xlsx")',
        'late = df[df["due"] < pd.Timestamp.today()]',
        'late.to_csv("late_orders.csv", index=False)',
        'print(f"{len(late)} late orders")',
    ]),
    ("DAX", "powerbi", "#F2C811", "Measures for Power BI", [
        '-- Share of orders that are late',
        'Late % =',
        'DIVIDE(',
        '  CALCULATE([Orders], Orders[Status] = "Late"),',
        '  [Orders])',
    ]),
    ("SQL", "@database", "#8FB8E8", "Queries behind apps and reports", [
        '-- Requests by status, busiest first',
        'SELECT status, COUNT(*) AS requests',
        'FROM dbo.Requests',
        'GROUP BY status',
        'ORDER BY requests DESC;',
    ]),
]
KEYWORDS = {"function", "const", "return", "SELECT", "FROM", "GROUP", "ORDER", "BY", "AS", "DESC"}

# label: icon (None for text only), icon colour
CHIPS = {
    "Microsoft Foundry": ("microsoftazure", "#4DA3FF"),
    "Copilot Studio": ("@agent", "#3CC8BB"),
    "LangChain": ("langchain", "#7FC8FF"),
    "LangGraph": ("langgraph", "#7FC8FF"),
    "LangSmith": ("langchain", "#7FC8FF"),
    "LlamaIndex": (None, None),
    "MCP": ("modelcontextprotocol", "#F1F3EE"),
    "Pinecone": (None, None),
    "Ollama": ("ollama", "#F1F3EE"),
    "LM Studio": ("lmstudio", "#A99BFF"),
    "Hugging Face": ("huggingface", "#FFD21E"),
    "Unsloth": (None, None),
    "GPT": ("openai", "#F1F3EE"),
    "Claude": ("claude", "#E58A6B"),
    "Gemini": ("googlegemini", "#9DB8FF"),
    "Llama": ("meta", "#4C9BFF"),
    "Qwen": ("qwen", "#A79BFF"),
    "DeepSeek": ("deepseek", "#7C93FF"),
    "Mistral": ("mistralai", "#FF8A3D"),
    "Phi": ("microsoft", "#6CC4FF"),
    "Gemma": ("google", "#8AB4F8"),
    "PyTorch": ("pytorch", "#FF7A5C"),
    "TensorFlow": ("tensorflow", "#FF9A3D"),
    "scikit-learn": ("scikitlearn", "#F7A64A"),
    "OpenCV": ("opencv", "#8C8CFF"),
}

# group, note, chips
AI = [
    ("Microsoft AI", "Foundry was Azure AI Foundry", ["Microsoft Foundry", "Copilot Studio"]),
    ("Agents and retrieval", "Chains, graphs and tools",
     ["LangChain", "LangGraph", "LangSmith", "LlamaIndex", "MCP", "Pinecone"]),
    ("Local models", "Running and fine-tuning", ["Ollama", "LM Studio", "Hugging Face", "Unsloth"]),
    ("Model families", "Hosted and open-weight",
     ["GPT", "Claude", "Gemini", "Llama", "Qwen", "DeepSeek", "Mistral", "Phi", "Gemma"]),
    ("Machine learning", "Training and vision", ["PyTorch", "TensorFlow", "scikit-learn", "OpenCV"]),
]
AI_USES = "Used for RAG, semantic search, agents that call tools, document extraction and LoRA fine-tuning."

# company, project, what it does, built with
WORK = [
    ("BNS Group", "Route optimisation engine",
     "Plans 100+ daily pharmacy delivery routes across depots, with time windows and vehicle capacity.",
     "Python, OR-Tools, TomTom API, Django REST"),
    ("BNS Group", "Market intelligence platform",
     "Scores pharmacies from NHS data so the sales team knows who to approach first.",
     "Django, pandas, PostgreSQL"),
    ("BNS Group", "Product monitoring scraper",
     "Watches the MHRA, BNF and EMC databases for product, licensing and compliance changes.",
     "Python, Scrapy, Celery, Redis"),
    ("BNS Group", "E-signing platform",
     "Document signing with OAuth2 sign-in and a full audit trail.",
     "Django REST, PostgreSQL, Docker"),
    ("Stag.AI", "HR platform and applicant tracking",
     "Recruitment, leave and attendance, with LLM-based CV parsing and candidate matching.",
     "Python, Django, React, FastAPI"),
    ("Stag.AI", "Knowledge base chatbot",
     "Answers staff questions from internal documents.",
     "LangChain, RAG, FastAPI, Pinecone"),
    ("Luxsh Technologies", "Customer service chatbot",
     "Cut customer response time by 60%.",
     "Python, Azure, Dialogflow, FastAPI"),
    ("Luxsh Technologies", "Stock analysis tool",
     "Generative AI market analysis that improved the team's efficiency by 15%.",
     "Python, Azure, Transformers"),
]

# role, company and dates, start, end (None = still there), as year fractions
NOW = 2027.0
EXPERIENCE = [
    ("D&A Associate Engineer", "BAT, Aug 2026 to now", 2026.58, None),
    ("Senior ML Engineer", "BNS Group, Feb to Jul 2026", 2026.08, 2026.58),
    ("Lead ML Engineer", "Stag.AI, Sep 2023 to now", 2023.67, None),
    ("Data Scientist and Cloud Specialist", "Luxsh Technologies, Aug 2023 to Dec 2025", 2023.58, 2026.0),
    ("AIoT Intern", "WIZnet India, Jan to May 2023", 2023.0, 2023.42),
]
EDUCATION = [
    "MSc Data Science, Christ University, Bengaluru, 2021 to 2023",
    "BSc Physics, Kannur University, Kerala, 2018 to 2021",
]

# file name: title, description
REPOS = {
    "local-llm": ("Local LLM chat", "Chat app for local Llama and DeepSeek models, built on Ollama"),
    "qwen": ("Qwen fine-tuning", "Notebook that fine-tunes Qwen3 14B with LoRA and Unsloth"),
    "bert": ("BERT chatbot", "Question answering over PDFs and web pages, with Django and React"),
    "selenium": ("Web automation", "Python and Selenium scripts for repetitive browser tasks"),
    "alexa": ("Smarter Alexa with ChatGPT", "Voice-controlled lighting with Alexa, ChatGPT and a Pico board"),
    "fire": ("Fire detector", "YOLOv5 fire detection that sets off an Arduino alarm"),
    "life": ("Life expectancy prediction", "Regression on WHO data, second place in a hackathon"),
}

TOOLBOX = [
    ("Languages", "Python, R, SQL, Java, C, HTML"),
    ("Databases", "PostgreSQL, MySQL, MariaDB, MongoDB, DynamoDB, Firebase"),
    ("Cloud and deployment", "Azure, AWS, Google Cloud, Docker, Heroku, CI/CD"),
    ("Web and APIs", "Django REST, FastAPI, Flask, Angular"),
    ("Data and charts", "pandas, NumPy, SciPy, Matplotlib, Plotly, Keras"),
]

LINKS = {  # lime buttons under the hero
    "portfolio": ("Portfolio", "@globe"),
    "linkedin": ("LinkedIn", "linkedin"),
    "email": ("Email", "@mail"),
    "hackerrank": ("HackerRank", "hackerrank"),
}
SOCIAL = {  # dark buttons under the contact panel
    "instagram": ("Instagram", "instagram"),
    "facebook": ("Facebook", "facebook"),
    "youtube": ("YouTube", "youtube"),
}

# ---------------------------------------------------------------- palette

CHARCOAL, INK, LINE, RULE = "#17191D", "#101216", "#3B4048", "#2A2E35"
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
    "@open": '<path fill="none" stroke="{c}" stroke-width="2.2" stroke-linecap="round" '
             'stroke-linejoin="round" d="M8 16L16 8M9.5 8H16v6.5"/>',
}


def fetch(name, url):
    path = CACHE / name
    if not path.exists():
        with urllib.request.urlopen(url, timeout=60) as response:
            path.write_bytes(response.read())
    return path


def fetch_all():
    CACHE.mkdir(exist_ok=True)
    names = {row[1] for row in FLOW + PLATFORM + CODE}
    names |= {row[0] for row in CHIPS.values()} | {row[1] for row in {**LINKS, **SOCIAL}.values()}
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


def measure(value, size, weight, font="inter"):
    return shape(value, size, weight, font)[2][-1]


def fit(value, size, weight, limit, font="inter"):
    """Returns the largest size, up to the one given, at which the text fits the limit."""
    while measure(value, size, weight, font) > limit:
        size -= 0.25
    return size


GLYPHS_USED = {}  # outlines of the glyphs in the image being drawn, each stored once


def text(value, x, y, size, weight, colour, font="inter"):
    """Returns (svg, width) for one line of text with its baseline at y."""
    hb_font, glyphs, stops, scale = shape(value, size, weight, font)
    uses = ""
    for glyph, offset in glyphs:
        key = f"{font[0]}{weight}-{glyph}"
        if key not in GLYPHS_USED:
            pen = SVGPathPen(None, ntos=lambda n: str(round(n)))
            hb_font.draw_glyph_with_pen(glyph, pen)
            GLYPHS_USED[key] = pen.getCommands()
        if GLYPHS_USED[key]:
            uses += f'<use href="#{key}" x="{offset / scale:.0f}"/>'
    return (f'<g transform="translate({x:.2f} {y:.2f}) scale({scale:.5f} -{scale:.5f})" '
            f'fill="{colour}">{uses}</g>'), stops[-1]


def wrap(value, size, weight, limit):
    lines, line = [], ""
    for word in value.split():
        longer = f"{line} {word}".strip()
        if line and measure(longer, size, weight) > limit:
            lines.append(line)
            line = word
        else:
            line = longer
    return lines + [line]


def block(lines, x, y, size, weight, colour, lead):
    return "".join(text(line, x, y + lead * row, size, weight, colour)[0] for row, line in enumerate(lines))


def heading(value, x, y, size, limit, colour=WHITE):
    return text(value, x, y, fit(value, size, 800, limit, "syne"), 800, colour, "syne")[0]


def icon(name, x, y, size, colour):
    if name.startswith("@"):
        body = GLYPHS[name].format(c=colour)
    else:
        source = (CACHE / f"{name}.svg").read_text(encoding="utf-8")
        body = "".join(f'<path fill="{colour}" d="{d}"/>' for d in re.findall(r'\sd="([^"]+)"', source))
    return f'<g transform="translate({x:.1f} {y:.1f}) scale({size / 24:.4f})">{body}</g>'


def rule(x1, x2, y, colour=RULE):
    return f'<path d="M{x1:.1f} {y:.1f}H{x2:.1f}" stroke="{colour}"/>'


def save(name, width, height, title, body):
    outlines = "".join(f'<path id="{key}" d="{d}"/>' for key, d in GLYPHS_USED.items() if d)
    GLYPHS_USED.clear()
    body = f"<defs>{outlines}</defs>{body}"
    (HERE / name).write_text(
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height:.0f}" '
        f'viewBox="0 0 {width} {height:.0f}" role="img"><title>{escape(title)}</title>{body}</svg>\n',
        encoding="utf-8", newline="\n")


def frame(width, height, body, fill=CHARCOAL, grid=True, style="", defs=""):
    """A rounded panel in the hero's style: charcoal with a faint dot grid."""
    dots = f'<rect width="{width}" height="{height:.0f}" fill="url(#grid)"/>' if grid else ""
    return (
        f'<defs><clipPath id="card"><rect width="{width}" height="{height:.0f}" rx="18"/></clipPath>'
        f'<pattern id="grid" width="22" height="22" patternUnits="userSpaceOnUse">'
        f'<circle cx="2" cy="2" r="1.1" fill="#2C3037"/></pattern>{defs}</defs>'
        + (f"<style>{style}</style>" if style else "")
        + f'<g clip-path="url(#card)"><rect width="{width}" height="{height:.0f}" fill="{fill}"/>{dots}{body}</g>')


def sizes(narrow):
    """Panel width, side padding and heading size."""
    return (440, 24, 31) if narrow else (880, 44, 46)


def suffix(narrow):
    return "-narrow" if narrow else ""


def pill(name, label, glyph, fill, ink, glyph_ink, stroke=None, height=38):
    path, width = text(label, 38, height / 2 + 5, 14, 600, ink)
    total = round(38 + width + 14)
    edge = f' stroke="{stroke}"' if stroke else ""
    body = f'<rect x=".5" y=".5" width="{total - 1}" height="{height - 1}" rx="9" fill="{fill}"{edge}/>'
    save(name, total, height, label, body + icon(glyph, 14, height / 2 - 8, 16, glyph_ink) + path)


# ---------------------------------------------------------------- panels

TILES = {  # icon size, name size, name weight, text size, line height, padding
    "big": (38, 28, 700, 16, 23, 24),
    "mid": (34, 22, 700, 14.5, 20.5, 22),
    "small": (26, 17, 650, 13, 18, 16),
}


def tile(item, x, y, width, style, height=None):
    """One colour block. Returns (svg, natural height)."""
    label, glyph, fill, ink, description = item
    mark, name, name_weight, size, lead, pad = TILES[style]
    lines = wrap(description, size, 450, width - 2 * pad)
    name_y = pad + mark + name * 1.25
    natural = name_y + lead * len(lines) + pad + 5
    body = f'<rect x="{x:.1f}" y="{y:.1f}" width="{width:.1f}" height="{height or natural:.1f}" rx="14" fill="{fill}"/>'
    body += icon(glyph, x + pad, y + pad, mark, ink) + text(label, x + pad, y + name_y, name, name_weight, ink)[0]
    return body + block(lines, x + pad, y + name_y + lead + 7, size, 450, ink, lead), natural


def platform(narrow):
    width, pad, head = sizes(narrow)
    inner, gap = width - 2 * pad, 12
    y = pad + head * 0.78
    body = heading("Power Platform", pad - 2, y, head, inner)
    y += 22 if narrow else 30
    body += text("The centre of my work at BAT.", pad, y, 14.5 if narrow else 17, 450, GREY)[0]
    y += 20 if narrow else 28
    if narrow:
        half = (inner - gap) / 2
        rows = [[(0, inner, "big")], [(1, inner, "mid")],
                [(2, half, "small"), (3, half, "small")], [(4, half, "small"), (5, half, "small")]]
    else:
        third, quarter = (inner - 2 * gap) / 3, (inner - 3 * gap) / 4
        rows = [[(0, inner - third - gap, "big"), (1, third, "mid")], [(i, quarter, "small") for i in range(2, 6)]]
    for row in rows:
        height, x = max(tile(PLATFORM[i], 0, 0, w, style)[1] for i, w, style in row), pad
        for i, w, style in row:
            body += tile(PLATFORM[i], x, y, w, style, height)[0]
            x += w + gap
        y += height + gap
    height = y - gap + pad
    save(f"platform{suffix(narrow)}.svg", width, height, "Power Platform", frame(width, height, body))


def code_line(line, x, y, size):
    """Colours one line of code: comments, strings, keywords and function names."""
    if line.lstrip().startswith(("//", "#", "--")):
        return text(line, x, y, size, 450, "#7E8590", "mono")[0]
    step, out, column = measure("0", size, 450, "mono"), "", 0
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


def scripts(narrow):
    """An editor window whose tabs change by themselves, one language every five seconds."""
    width, pad, head = sizes(narrow)
    intro = "When a connector can't do the job, I write the missing piece."
    y = pad + head * 0.78
    body = heading("Scripts", pad - 2, y, head, width - 2 * pad)
    if narrow:
        lines = wrap(intro, 14.5, 450, width - 2 * pad)
        body += block(lines, pad, y + 26, 14.5, 450, GREY, 20)
        note_y = y + 26 + 20 * len(lines) + 12
        left, top, wide, size, lead, tab_size, tab_pad, bar = pad, note_y + 18, width - 2 * pad, 12.5, 21, 11.5, 7, 34
    else:
        body += block(wrap(intro, 17, 450, 216), pad, y + 36, 17, 450, GREY, 24)
        left, top, wide, size, lead, tab_size, tab_pad, bar = 300, pad, 536, 16.5, 28, 14, 13, 42
    inset = (wide - 48 * measure("0", size, 450, "mono")) / 2
    tall = bar + 32 + 4 * lead + 24
    height = top + tall + pad
    if not narrow:
        note_y = height - pad - 6

    body += (f'<clipPath id="window"><rect x="{left}" y="{top:.0f}" width="{wide}" height="{tall:.0f}" rx="12"/></clipPath>'
             f'<g clip-path="url(#window)"><rect x="{left}" y="{top:.0f}" width="{wide}" height="{tall:.0f}" fill="{INK}"/>'
             f'<rect x="{left}" y="{top:.0f}" width="{wide}" height="{bar}" fill="#1D2026"/>')
    slots, notes, x, count = "", "", left, len(CODE)
    for index, (label, glyph, colour, use, lines) in enumerate(CODE):
        assert len(lines) == 5 and max(map(len, lines)) <= 48, label
        tab = measure(label, tab_size, 600) + 2 * tab_pad
        base = top + bar / 2 + tab_size * 0.36
        body += text(label, x + tab_pad, base, tab_size, 600, GREY)[0]
        active = (f'<rect x="{x:.1f}" y="{top:.0f}" width="{tab:.1f}" height="{bar}" fill="{INK}"/>'
                  f'<rect x="{x:.1f}" y="{top:.0f}" width="{tab:.1f}" height="3" fill="{LIME}"/>')
        active += text(label, x + tab_pad, base, tab_size, 600, WHITE)[0]
        for row, line in enumerate(lines):
            active += code_line(line, left + inset, top + bar + 32 + lead * row, size)
        mark = 15 if narrow else 20
        note = icon(glyph, pad, note_y - mark * 0.8, mark, colour)
        note += text(use, pad + mark + 8, note_y, 13.5 if narrow else 15.5, 600, LIME)[0]
        slots += f'<g class="slot s{index}">{active}</g>'
        notes += f'<g class="slot s{index}">{note}</g>'
        x += tab
    body += f'{slots}</g>{notes}<rect x="{left + .5}" y="{top + .5:.1f}" width="{wide - 1}" height="{tall - 1:.0f}" rx="12" fill="none" stroke="{LINE}"/>'

    cycle, style = 5 * count, ""
    for index in range(count):
        start, end = 100 * index / count, 100 * (index + 1) / count
        first = "0%{opacity:1}" if index == 0 else f"0%{{opacity:0}}{start:.2f}%{{opacity:1}}"
        style += (f".s{index}{{opacity:{int(index == 0)};animation:s{index} {cycle}s step-end infinite}}"
                  f"@keyframes s{index}{{{first}{end:.2f}%{{opacity:0}}100%{{opacity:0}}}}")
    style += "@media (prefers-reduced-motion:reduce){.slot{animation:none}}"
    save(f"scripts{suffix(narrow)}.svg", width, height, "Scripts and automation", frame(width, height, body, style=style))


def chip(label, x, y, tall, size):
    glyph, colour = CHIPS[label]
    start = 35 if glyph else 13
    wide = round(start + measure(label, size, 600) + 13)
    body = (f'<rect x="{x + .5:.1f}" y="{y + .5:.1f}" width="{wide - 1}" height="{tall - 1}" rx="8" '
            f'fill="{CHIP}" stroke="{LINE}"/>')
    if glyph:
        body += icon(glyph, x + 12, y + tall / 2 - 8, 16, colour)
    return body + text(label, x + start, y + tall / 2 + size * 0.36, size, 600, WHITE)[0], wide


def chips(labels, left, right, y, tall, size, gap=8):
    """Lays chips out left to right, wrapping at the right edge. Returns (svg, y after the last row)."""
    body, x = "", left
    for label in labels:
        wide = chip(label, 0, 0, tall, size)[1]
        if x > left and x + wide > right:
            x, y = left, y + tall + gap
        body += chip(label, x, y, tall, size)[0]
        x += wide + gap
    return body, y + tall


def ai(narrow):
    width, pad, head = sizes(narrow)
    right = width - pad
    y = pad + (head if narrow else 40) * 0.78
    body = heading("AI and language models", pad - 2, y, head if narrow else 40, right - pad)
    y += 22 if narrow else 30
    for group, note, labels in AI:
        body += rule(pad, right, y)
        if narrow:
            body += text(group, pad, y + 26, 14.5, 650, WHITE)[0]
            note_width = measure(note, 12.5, 450)
            body += text(note, right - note_width, y + 26, 12.5, 450, GREY)[0]
            drawn, y = chips(labels, pad, right, y + 40, 30, 13, 7)
            y += 16
        else:
            body += text(group, pad, y + 35, 16, 650, WHITE)[0] + text(note, pad, y + 55, 13, 450, GREY)[0]
            drawn, bottom = chips(labels, 250, right, y + 16, 34, 14.5)
            y = max(bottom + 16, y + 72)
        body += drawn
    lines = wrap(AI_USES, 13.5 if narrow else 15.5, 550, right - pad)
    lead = 19 if narrow else 22
    band = 36 + lead * len(lines)
    body += f'<rect y="{y:.1f}" width="{width}" height="{band}" fill="{LIME}"/>'
    body += block(lines, pad, y + 18 + lead * 0.72, 13.5 if narrow else 15.5, 550, CHARCOAL, lead)
    height = y + band
    save(f"ai{suffix(narrow)}.svg", width, height, "AI and language models", frame(width, height, body))


def work(narrow):
    width, pad, head = sizes(narrow)
    right, gap = width - pad, 28
    y = pad + head * 0.78
    body = heading("Production work", pad - 2, y, head, right - pad)
    y += 22 if narrow else 30
    body += text("Built for employers and clients, so the code is private.", pad, y, 14 if narrow else 17, 450, GREY)[0]
    y += 14 if narrow else 22
    columns = 1 if narrow else 2
    cell = (right - pad - gap * (columns - 1)) / columns
    name_size, size, lead = (16.5, 13.5, 19) if narrow else (19, 14.5, 21)
    wrapped = [wrap(row[2], size, 450, cell) for row in WORK]
    for first in range(0, len(WORK), columns):
        body += rule(pad, right, y)
        rows = max(len(wrapped[i]) for i in range(first, first + columns))
        for column in range(columns):
            company, name, _, stack = WORK[first + column]
            x = pad + column * (cell + gap)
            body += text(company, x, y + 28, 13, 600, LIME)[0] + text(name, x, y + 53, name_size, 650, WHITE)[0]
            body += block(wrapped[first + column], x, y + 53 + lead + 4, size, 450, SOFT, lead)
            body += text(stack, x, y + 53 + lead * (rows + 1) + 8, 12.5, 450, "#8B929C", "mono")[0]
        y += 53 + lead * (rows + 1) + 8 + 24
    height = y + pad - 18
    save(f"work{suffix(narrow)}.svg", width, height, "Production work", frame(width, height, body))


def experience(narrow):
    """A timeline: one bar per job, so the overlap between jobs is visible."""
    width, pad, head = sizes(narrow)
    right = width - pad
    y = pad + head * 0.78
    body = heading("Experience", pad - 2, y, head, right - pad)
    start, end = 2023.0, 2027.25
    chart = pad if narrow else 384
    tall = 84 if narrow else 58
    top = y + (44 if narrow else 40)

    def at(year):
        return chart + (year - start) / (end - start) * (right - chart)

    bottom = top + tall * len(EXPERIENCE)
    for year in range(2023, 2028):
        body += f'<path d="M{at(year):.1f} {top - 6:.1f}V{bottom:.1f}" stroke="{RULE}"/>'
        body += text(str(year), at(year) + 5, top - 10, 12.5, 500, "#8B929C")[0]
    for row, (role, where, began, ended) in enumerate(EXPERIENCE):
        line = top + row * tall
        current = row == 0
        body += rule(pad, right, line)
        role_size = fit(role, 15 if narrow else 16.5, 650, right - pad if narrow else chart - pad - 20)
        body += text(role, pad, line + 26, role_size, 650, WHITE)[0]
        body += text(where, pad, line + 46, 13, 450, LIME if current else GREY)[0]
        bar, colour = line + (58 if narrow else 22), LIME if current else "#7B838E"
        x1, x2 = at(began), at(ended or NOW)
        body += f'<rect x="{x1:.1f}" y="{bar}" width="{x2 - x1:.1f}" height="14" rx="7" fill="{colour}"/>'
        if ended is None:  # three dots: still going
            for dot in range(3):
                body += f'<circle cx="{x2 + 9 + dot * 9:.1f}" cy="{bar + 7}" r="2.5" fill="{colour}"/>'
    body += rule(pad, right, bottom)
    y = bottom + 32
    for line in EDUCATION:
        parts = wrap(line, 13 if narrow else 15, 450, right - pad)
        body += block(parts, pad, y, 13 if narrow else 15, 450, SOFT, 19)
        y += 19 * len(parts) + 5
    height = y - 24 + pad
    save(f"experience{suffix(narrow)}.svg", width, height, "Experience", frame(width, height, body))


def open_source(narrow):
    """A title strip plus one clickable strip per repository."""
    width, pad, _ = sizes(narrow)
    right = width - pad
    note = "Projects on my personal GitHub account"
    if narrow:
        body = heading("Open source", pad - 2, 42, 25, right - pad) + text(note, pad, 66, 13, 450, GREY)[0]
        save("repos-narrow.svg", width, 86, "Open source", frame(width, 86, body))
    else:
        body = heading("Open source", pad - 2, 50, 31, 400)
        body += text(note, right - measure(note, 15, 450), 48, 15, 450, GREY)[0]
        save("repos.svg", width, 78, "Open source", frame(width, 78, body))
    for key, (name, description) in REPOS.items():
        if narrow:
            lines = wrap(description, 13.5, 450, right - pad - 26)
            height = 50 + 19 * len(lines) + 14
            body = text(name, pad, 31, 15.5, 650, WHITE)[0] + block(lines, pad, 52, 13.5, 450, SOFT, 19)
            body += icon("@open", right - 18, 14, 20, LIME)
        else:
            height = 58
            body = text(name, pad, 35, 16.5, 650, WHITE)[0] + icon("@open", right - 20, 18, 22, LIME)
            size = fit(description, 15, 450, right - 40 - 300)
            body += text(description, 300, 35, size, 450, SOFT)[0]
        save(f"repo-{key}{suffix(narrow)}.svg", width, height, f"{name}: {description}",
             frame(width, height, body, grid=False))


def toolbox(narrow):
    width, pad, _ = sizes(narrow)
    right = width - pad
    y = pad + (25 if narrow else 31) * 0.78
    body = heading("Also in the toolbox", pad - 2, y, 25 if narrow else 31, right - pad)
    y += 22 if narrow else 26
    for area, tools in TOOLBOX:
        body += rule(pad, right, y)
        if narrow:
            lines = wrap(tools, 13.5, 450, right - pad)
            body += text(area, pad, y + 25, 14, 650, WHITE)[0] + block(lines, pad, y + 45, 13.5, 450, SOFT, 19)
            y += 45 + 19 * len(lines) - 4
        else:
            body += text(area, pad, y + 27, 15.5, 650, WHITE)[0] + text(tools, 260, y + 27, 15.5, 450, SOFT)[0]
            y += 44
    height = y + pad - 12
    save(f"toolbox{suffix(narrow)}.svg", width, height, "Also in the toolbox", frame(width, height, body))


def contact(narrow):
    width, pad, head = sizes(narrow)
    right = width - pad
    note = "Ask me about Power Platform, automation or practical uses of AI."
    if narrow:
        body = heading("Get in touch", pad - 2, 58, 34, right - pad, CHARCOAL)
        body += text(EMAIL, pad, 94, fit(EMAIL, 21, 650, right - pad), 650, CHARCOAL)[0]
        lines = wrap(note, 14, 500, right - pad)
        body += block(lines, pad, 122, 14, 500, CHARCOAL, 20)
        height = 122 + 20 * len(lines) + 8
    else:
        body = heading("Get in touch", pad - 2, 92, 52, 560, CHARCOAL) + text(EMAIL, pad, 138, 25, 650, CHARCOAL)[0]
        body += text(note, pad, 170, 16, 500, CHARCOAL)[0] + icon("@mail", right - 112, 46, 112, CHARCOAL)
        height = 208
    save(f"contact{suffix(narrow)}.svg", width, height, f"Get in touch: {EMAIL}",
         frame(width, height, body, fill=LIME, grid=False))


# ---------------------------------------------------------------- hero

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
    style = (".pulse{stroke-dasharray:46 900;animation:run 5s linear infinite}"
             "@keyframes run{from{stroke-dashoffset:46}to{stroke-dashoffset:-560}}"
             ".caret{animation:blink 1s steps(1) infinite}@keyframes blink{50%{opacity:0}}.still{display:none}"
             "@media (prefers-reduced-motion:reduce){.pulse{animation:none;opacity:0}"
             ".typed{display:none}.still{display:inline}}")
    parts = [f'<rect x="{split}" width="{width - split}" height="{height}" fill="{LIME}"/>']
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
        parts.append(text(label, x + (node - measure(label, 16, 550)) / 2, top + node + 26, 16, 550, GREY)[0])

    photo = base64.b64encode((HERE / "avatar.webp").read_bytes()).decode()
    parts.append(f'<image x="528" y="14" width="392" height="490" href="data:image/webp;base64,{photo}"/>')
    save("hero.svg", width, height, f"{' '.join(NAME)}, {ROLE}", frame(width, height, "".join(parts), style=style))


if __name__ == "__main__":
    fetch_all()
    for old in HERE.glob("*.svg"):  # every svg here is generated by this script
        old.unlink()
    hero()
    for narrow in (False, True):
        for panel in (platform, scripts, ai, work, experience, open_source, toolbox, contact):
            panel(narrow)
    for key, (label, glyph) in LINKS.items():
        pill(f"link-{key}.svg", label, glyph, LIME, CHARCOAL, CHARCOAL)
    for key, (label, glyph) in SOCIAL.items():
        pill(f"link-{key}.svg", label, glyph, CHARCOAL, WHITE, LIME, LINE)
    print(f"Built {len(list(HERE.glob('*.svg')))} images in {HERE}")
