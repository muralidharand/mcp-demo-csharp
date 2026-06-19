"""Generate MCP Demo PowerPoint presentation."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── Colour palette ─────────────────────────────────────────────────────────
C_DARK   = RGBColor(0x0D, 0x1B, 0x2A)   # near-black navy
C_BLUE   = RGBColor(0x1B, 0x4F, 0x72)   # deep blue
C_TEAL   = RGBColor(0x17, 0x8C, 0x8C)   # accent teal
C_AMBER  = RGBColor(0xF0, 0xA5, 0x00)   # accent amber
C_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
C_LGRAY  = RGBColor(0xF0, 0xF4, 0xF8)   # light bg for body
C_MGRAY  = RGBColor(0xC5, 0xD3, 0xE0)   # divider / subtle text
C_GREEN  = RGBColor(0x1A, 0x8C, 0x4E)
C_RED    = RGBColor(0xC0, 0x39, 0x2B)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]   # completely blank layout

# ── low-level helpers ───────────────────────────────────────────────────────

def rgb(r,g,b): return RGBColor(r,g,b)

def add_rect(slide, l, t, w, h, fill=None, line=None, line_w=None):
    shape = slide.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    shape.line.fill.background()
    if fill:
        shape.fill.solid(); shape.fill.fore_color.rgb = fill
    else:
        shape.fill.background()
    if line:
        shape.line.color.rgb = line
        if line_w: shape.line.width = line_w
    else:
        shape.line.fill.background()
    return shape

def add_text(slide, text, l, t, w, h,
             size=18, bold=False, color=C_DARK, align=PP_ALIGN.LEFT,
             wrap=True, italic=False):
    txb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    txb.word_wrap = wrap
    tf = txb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txb

def add_para(tf, text, size=16, bold=False, color=C_DARK,
             align=PP_ALIGN.LEFT, space_before=0, indent=0, italic=False):
    p = tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.level = indent
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return p

def add_bullet_box(slide, bullets, l, t, w, h,
                   size=15, color=C_DARK, bullet_char="▸ ",
                   title=None, title_size=17, title_color=C_TEAL,
                   bg=None, pad=0.15):
    if bg:
        add_rect(slide, l, t, w, h, fill=bg)
    x0 = l + pad; y0 = t + pad
    txb = slide.shapes.add_textbox(Inches(x0), Inches(y0),
                                   Inches(w-2*pad), Inches(h-2*pad))
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    first = True
    if title:
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run(); r.text = title
        r.font.size = Pt(title_size); r.font.bold = True
        r.font.color.rgb = title_color
        first = False
    for b in bullets:
        if first:
            p = tf.paragraphs[0]; first = False
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = bullet_char + b
        r.font.size = Pt(size)
        r.font.color.rgb = color
    return txb

def slide_header(slide, title, subtitle=None,
                 bg=C_BLUE, fg=C_WHITE, sub_fg=C_MGRAY):
    add_rect(slide, 0, 0, 13.33, 1.25, fill=bg)
    add_text(slide, title, 0.35, 0.10, 12.5, 0.75,
             size=28, bold=True, color=fg, align=PP_ALIGN.LEFT)
    if subtitle:
        add_text(slide, subtitle, 0.35, 0.80, 12.5, 0.38,
                 size=14, color=sub_fg, align=PP_ALIGN.LEFT)
    add_rect(slide, 0, 1.25, 13.33, 0.06, fill=C_TEAL)

def slide_bg(slide, color=C_LGRAY):
    add_rect(slide, 0, 0, 13.33, 7.5, fill=color)

# ── Tag/badge helper ────────────────────────────────────────────────────────
def badge(slide, label, l, t, w=1.6, h=0.32, bg=C_TEAL, fg=C_WHITE, size=11):
    add_rect(slide, l, t, w, h, fill=bg)
    add_text(slide, label, l, t, w, h, size=size, bold=True,
             color=fg, align=PP_ALIGN.CENTER)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 1 — Title
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
add_rect(sl, 0, 0, 13.33, 7.5, fill=C_DARK)
add_rect(sl, 0, 0, 13.33, 0.08, fill=C_TEAL)
add_rect(sl, 0, 7.42, 13.33, 0.08, fill=C_AMBER)

add_text(sl, "MCP in Action", 1, 1.6, 11, 1.2,
         size=52, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
add_text(sl, "API  ·  Model Context Protocol  ·  Agent-to-Agent",
         1, 2.9, 11, 0.6, size=22, color=C_TEAL, align=PP_ALIGN.CENTER)
add_text(sl,
         "From Fundamentals to .NET 9 Implementation & AWS Kiro Integration",
         1, 3.55, 11, 0.55, size=16, color=C_MGRAY, align=PP_ALIGN.CENTER,
         italic=True)

add_rect(sl, 3.5, 4.4, 6.33, 0.04, fill=C_AMBER)

add_text(sl, "Built with  ModelContextProtocol  v0.3  ·  .NET 9  ·  C#",
         1, 4.65, 11, 0.4, size=13, color=C_MGRAY, align=PP_ALIGN.CENTER)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 2 — Agenda
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "Agenda", "What we'll cover today")

cols = [
    ("Foundations", C_BLUE, [
        "What is an API and why do we need it?",
        "What is MCP and why do we need it?",
        "What is A2A and why do we need it?",
        "API vs MCP vs A2A — side-by-side comparison",
    ]),
    ("Our .NET Demo", C_TEAL, [
        "Demo architecture overview",
        "Why CallerApp can't call McpServer directly",
        "Why we need McpClient",
        "How AWS Kiro calls McpServer directly",
    ]),
    ("Deep Dive Q&A", C_AMBER, [
        "MCP communication protocols",
        "Languages & runtimes supported",
        "MCP Server best practices",
        "MCP Client patterns",
        "AWS Kiro MCP integration tips",
    ]),
]

for i, (title, color, items) in enumerate(cols):
    x = 0.3 + i * 4.35
    add_rect(sl, x, 1.45, 4.1, 5.7, fill=C_WHITE)
    add_rect(sl, x, 1.45, 4.1, 0.42, fill=color)
    add_text(sl, title, x+0.1, 1.47, 3.9, 0.38,
             size=16, bold=True, color=C_WHITE)
    txb = slide.shapes.add_textbox if False else None
    bx = slide.shapes.add_textbox(Inches(x+0.15), Inches(1.95),
                                   Inches(3.8), Inches(5.0)) if False else None
    # use helper
    add_bullet_box(sl, items, x, 1.87, 4.1, 5.28,
                   size=13, color=C_DARK, bullet_char="• ", pad=0.18)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 3 — What is an API?
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "What is an API?",
             "Application Programming Interface — the universal integration layer")

add_rect(sl, 0.3, 1.45, 8.5, 5.7, fill=C_WHITE)
txb = sl.shapes.add_textbox(Inches(0.5), Inches(1.55), Inches(8.1), Inches(5.5))
txb.word_wrap = True
tf = txb.text_frame; tf.word_wrap = True

add_para(tf, "Definition", size=17, bold=True, color=C_BLUE)
add_para(tf, "A contract that lets two software systems communicate. One side exposes"
             " capabilities (server), the other consumes them (client) using a"
             " well-defined interface.", size=14, color=C_DARK)

add_para(tf, "", size=8)
add_para(tf, "Why do we need APIs?", size=17, bold=True, color=C_BLUE)
for b in [
    "Decouple systems — frontend, backend, mobile all talk the same language",
    "Reuse business logic across multiple consumers",
    "Enable third-party integrations without exposing internals",
    "Scale independently — API gateway, versioning, rate limiting",
]:
    add_para(tf, "▸  " + b, size=13, color=C_DARK)

add_para(tf, "", size=8)
add_para(tf, "When to use an API?", size=17, bold=True, color=C_BLUE)
for b in [
    "Exposing data or logic to other systems (REST, GraphQL, gRPC)",
    "Mobile apps talking to a backend service",
    "Microservice-to-microservice calls",
    "Any human-triggered or system-triggered request/response flow",
]:
    add_para(tf, "▸  " + b, size=13, color=C_DARK)

# right panel
add_rect(sl, 9.0, 1.45, 4.03, 5.7, fill=C_BLUE)
txb2 = sl.shapes.add_textbox(Inches(9.15), Inches(1.6), Inches(3.73), Inches(5.4))
tf2 = txb2.text_frame; tf2.word_wrap = True
add_para(tf2, "API Types", size=16, bold=True, color=C_WHITE)
types = [
    ("REST",    "HTTP verbs + JSON, most common"),
    ("GraphQL", "Query exactly what you need"),
    ("gRPC",    "High-perf, binary, streaming"),
    ("WebSocket","Bi-directional real-time"),
    ("SDK/Lib", "In-process, no network"),
]
for name, desc in types:
    add_para(tf2, f"▸ {name}", size=14, bold=True, color=C_AMBER)
    add_para(tf2, f"   {desc}", size=12, color=C_MGRAY)
    add_para(tf2, "", size=6)

badge(sl, "Foundation", 0.35, 7.1, w=1.3, h=0.28, bg=C_BLUE)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 4 — What is MCP?
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "What is MCP?",
             "Model Context Protocol — the USB-C port for AI tools")

add_rect(sl, 0.3, 1.45, 8.5, 5.7, fill=C_WHITE)
txb = sl.shapes.add_textbox(Inches(0.5), Inches(1.55), Inches(8.1), Inches(5.5))
tf = txb.text_frame; tf.word_wrap = True

add_para(tf, "Definition", size=17, bold=True, color=C_TEAL)
add_para(tf, "An open standard (Anthropic, 2024) that lets LLMs and AI assistants"
             " discover and invoke external tools, data sources, and services via"
             " a unified JSON-RPC 2.0 protocol.", size=14, color=C_DARK)

add_para(tf, "", size=8)
add_para(tf, "Why do we need MCP?", size=17, bold=True, color=C_TEAL)
for b in [
    "Every AI tool had its own custom integration — MCP standardises them",
    "AI models can auto-discover what tools exist (no hardcoding)",
    "Separates AI reasoning from tool execution cleanly",
    "Works across any LLM or AI IDE that supports the protocol",
    "Open standard — not locked to a single vendor",
]:
    add_para(tf, "▸  " + b, size=13, color=C_DARK)

add_para(tf, "", size=8)
add_para(tf, "When to use MCP?", size=17, bold=True, color=C_TEAL)
for b in [
    "Your LLM needs to call external tools (databases, APIs, calculators)",
    "Building AI-powered IDEs, chat assistants, or copilots",
    "Exposing your services to any MCP-compatible AI client",
    "Replacing ad-hoc function-calling with a discoverable standard",
]:
    add_para(tf, "▸  " + b, size=13, color=C_DARK)

# right panel
add_rect(sl, 9.0, 1.45, 4.03, 5.7, fill=C_TEAL)
txb2 = sl.shapes.add_textbox(Inches(9.15), Inches(1.6), Inches(3.73), Inches(5.4))
tf2 = txb2.text_frame; tf2.word_wrap = True
add_para(tf2, "MCP Core Concepts", size=16, bold=True, color=C_WHITE)
for name, desc in [
    ("Server",    "Exposes tools, resources, prompts"),
    ("Client",    "Connects to server, calls tools"),
    ("Tool",      "A callable function with schema"),
    ("Resource",  "Data/file exposed to LLM"),
    ("Prompt",    "Reusable prompt template"),
    ("Transport", "stdio / HTTP+SSE / WebSocket"),
]:
    add_para(tf2, f"▸ {name}", size=14, bold=True, color=C_AMBER)
    add_para(tf2, f"   {desc}", size=12, color=C_MGRAY)
    add_para(tf2, "", size=5)

badge(sl, "Key Protocol", 0.35, 7.1, w=1.5, h=0.28, bg=C_TEAL)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 5 — What is A2A?
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "What is A2A?",
             "Agent-to-Agent Protocol — orchestrating AI agents at scale")

add_rect(sl, 0.3, 1.45, 8.5, 5.7, fill=C_WHITE)
txb = sl.shapes.add_textbox(Inches(0.5), Inches(1.55), Inches(8.1), Inches(5.5))
tf = txb.text_frame; tf.word_wrap = True

add_para(tf, "Definition", size=17, bold=True, color=C_AMBER)
add_para(tf, "An open protocol (Google, 2025) that enables AI agents to communicate,"
             " delegate tasks, and collaborate with other AI agents — each agent"
             " publishes an Agent Card describing its capabilities.", size=14, color=C_DARK)

add_para(tf, "", size=8)
add_para(tf, "Why do we need A2A?", size=17, bold=True, color=C_AMBER)
for b in [
    "Complex tasks require multiple specialised agents working together",
    "Agents need to discover and trust other agents dynamically",
    "Provides a standard for task delegation between agent systems",
    "Handles long-running, multi-step agentic workflows",
    "Enables cross-vendor agent collaboration (open standard)",
]:
    add_para(tf, "▸  " + b, size=13, color=C_DARK)

add_para(tf, "", size=8)
add_para(tf, "When to use A2A?", size=17, bold=True, color=C_AMBER)
for b in [
    "Multi-agent pipelines (research → write → review → publish)",
    "Orchestrator agent delegating to specialist sub-agents",
    "Enterprise workflows spanning multiple AI systems",
    "When tasks exceed a single agent's context or capability",
]:
    add_para(tf, "▸  " + b, size=13, color=C_DARK)

add_rect(sl, 9.0, 1.45, 4.03, 5.7, fill=rgb(0x7D, 0x3C, 0x00))
txb2 = sl.shapes.add_textbox(Inches(9.15), Inches(1.6), Inches(3.73), Inches(5.4))
tf2 = txb2.text_frame; tf2.word_wrap = True
add_para(tf2, "A2A Core Concepts", size=16, bold=True, color=C_WHITE)
for name, desc in [
    ("Agent Card",  "JSON capability manifest"),
    ("Task",        "Unit of delegated work"),
    ("Message",     "Turn in a conversation"),
    ("Artifact",    "Task output/result"),
    ("Push Notify", "Async task updates"),
    ("Auth",        "OAuth2 / API key"),
]:
    add_para(tf2, f"▸ {name}", size=14, bold=True, color=C_AMBER)
    add_para(tf2, f"   {desc}", size=12, color=C_MGRAY)
    add_para(tf2, "", size=5)

badge(sl, "Emerging", 0.35, 7.1, w=1.3, h=0.28, bg=rgb(0x7D,0x3C,0x00))

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 6 — API vs MCP vs A2A Comparison
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "API vs MCP vs A2A",
             "Choosing the right communication standard for your use case")

# Table-style comparison
headers = ["Dimension", "API", "MCP", "A2A"]
rows = [
    ["Purpose",         "System integration",     "AI ↔ Tool connection",    "Agent ↔ Agent delegation"],
    ["Initiated by",    "Any client/service",     "AI model / LLM",          "Orchestrator AI agent"],
    ["Discovery",       "OpenAPI / docs",          "Dynamic tools/list",      "Agent Card (.json)"],
    ["Protocol",        "HTTP REST / gRPC",        "JSON-RPC 2.0",            "HTTP + JSON-RPC"],
    ["Transport",       "HTTP, TCP, WS",           "stdio, HTTP+SSE, WS",     "HTTP (push notify)"],
    ["Schema",          "OpenAPI / Protobuf",      "JSON Schema per tool",    "Agent Card + task schema"],
    ["Auth",            "API key / OAuth",         "None built-in (custom)",  "OAuth2 / API key"],
    ["Task duration",   "Short (req/resp)",        "Short (tool call)",       "Long-running async"],
    ["Who uses it",     "Devs, services, apps",   "LLMs, AI IDEs, copilots", "AI orchestrators"],
    ["Maturity",        "Very mature",             "Growing fast (2024+)",    "Emerging (2025)"],
]

col_w = [2.8, 2.6, 3.3, 3.3]
col_x = [0.25, 3.15, 5.85, 9.25]
col_colors = [C_DARK, C_BLUE, C_TEAL, rgb(0x7D,0x3C,0x00)]

row_h = 0.47
start_y = 1.45

# header row
for j, (hdr, cx, cw, cc) in enumerate(zip(headers, col_x, col_w, col_colors)):
    add_rect(sl, cx, start_y, cw, 0.42, fill=cc)
    add_text(sl, hdr, cx+0.05, start_y+0.04, cw-0.1, 0.34,
             size=14, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

for i, row in enumerate(rows):
    y = start_y + 0.42 + i * row_h
    bg = C_WHITE if i % 2 == 0 else C_LGRAY
    for j, (cell, cx, cw) in enumerate(zip(row, col_x, col_w)):
        add_rect(sl, cx, y, cw, row_h, fill=bg,
                 line=C_MGRAY, line_w=Pt(0.5))
        fc = C_DARK if j > 0 else C_BLUE
        add_text(sl, cell, cx+0.08, y+0.04, cw-0.12, row_h-0.06,
                 size=12, bold=(j == 0), color=fc)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 7 — Demo Architecture Overview
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "Demo Architecture",
             "Three .NET 9 apps connected via the Model Context Protocol")

# boxes
boxes = [
    (0.4,  2.5, 2.8, 2.4, C_BLUE,  "CallerApp",      ["Console app",  "Orchestrates calls", "Uses MCP client lib", "dotnet run"]),
    (3.9,  2.5, 2.8, 2.4, C_TEAL,  "McpDemoClient",  ["Interactive CLI","MathMcpClient class","Demo + interactive","dotnet run"]),
    (7.4,  2.5, 2.8, 2.4, C_DARK,  "McpDemoServer",  ["MCP Server","7 math tools","stdio transport","Always-on process"]),
    (10.9, 2.5, 2.1, 2.4, rgb(0x7D,0x3C,0x00), "AWS Kiro", ["AI IDE","Built-in MCP client",".kiro/mcp.json","LLM prompting"]),
]

for bx, by, bw, bh, color, title, items in boxes:
    add_rect(sl, bx, by, bw, bh, fill=color)
    add_text(sl, title, bx+0.1, by+0.08, bw-0.2, 0.38,
             size=16, bold=True, color=C_WHITE)
    add_rect(sl, bx, by+0.42, bw, 0.03, fill=C_AMBER)
    txb = sl.shapes.add_textbox(Inches(bx+0.12), Inches(by+0.52),
                                 Inches(bw-0.24), Inches(bh-0.65))
    tf = txb.text_frame; tf.word_wrap = True
    for item in items:
        p = tf.add_paragraph() if items.index(item) > 0 else tf.paragraphs[0]
        r = p.add_run(); r.text = "• " + item
        r.font.size = Pt(12); r.font.color.rgb = C_MGRAY

# arrows
def arrow_label(sl, lx, ly, lw, lh, label, color=C_DARK):
    add_rect(sl, lx, ly, lw, 0.04, fill=color)
    add_rect(sl, lx+lw-0.04, ly-0.1, 0.04, 0.24, fill=color)
    add_text(sl, label, lx, ly+0.06, lw, 0.28,
             size=10, color=color, align=PP_ALIGN.CENTER, italic=True)

arrow_label(sl, 3.2, 3.6, 0.7, 0.3, "MCP/stdio", C_TEAL)
arrow_label(sl, 6.7, 3.6, 0.7, 0.3, "MCP/stdio", C_TEAL)
arrow_label(sl, 10.2, 3.6, 0.7, 0.3, "MCP/stdio", C_TEAL)

# .kiro/mcp.json label
add_rect(sl, 3.0, 5.5, 7.0, 0.85, fill=C_WHITE)
add_rect(sl, 3.0, 5.5, 7.0, 0.06, fill=C_AMBER)
add_text(sl, ".kiro/mcp.json  — Kiro reads this file to know how to start the MCP server",
         3.1, 5.6, 6.8, 0.35, size=13, color=C_DARK, bold=False)
add_text(sl, '{ "command": "dotnet", "args": ["run","--project","McpDemoServer/..."] }',
         3.1, 5.93, 6.8, 0.35, size=11, color=C_BLUE, italic=True)

# legend
for i, (label, color) in enumerate([("CallerApp", C_BLUE),
                                     ("McpDemoClient", C_TEAL),
                                     ("McpDemoServer", C_DARK),
                                     ("AWS Kiro", rgb(0x7D,0x3C,0x00))]):
    add_rect(sl, 0.4+i*3.2, 7.1, 0.22, 0.22, fill=color)
    add_text(sl, label, 0.65+i*3.2, 7.08, 2.8, 0.26, size=11, color=C_DARK)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 8 — Why can't CallerApp call McpServer directly?
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "Why Can't CallerApp Call McpServer Directly?",
             "Understanding the MCP protocol layer and what McpClient provides")

# Left — What you'd need to do manually
add_rect(sl, 0.3, 1.45, 5.9, 5.7, fill=C_WHITE)
txb = sl.shapes.add_textbox(Inches(0.45), Inches(1.55), Inches(5.6), Inches(5.5))
tf = txb.text_frame; tf.word_wrap = True
add_para(tf, "Without McpClient — you'd need to:", size=16, bold=True, color=C_RED)
manual = [
    "Spawn McpDemoServer as a child process",
    "Open & manage stdin/stdout pipes",
    "Implement JSON-RPC 2.0 message framing",
    "Send 'initialize' handshake and await 'initialized'",
    "Parse capability negotiation response",
    "Call 'tools/list' and deserialise tool schemas",
    "Build 'tools/call' request with correct JSON params",
    "Parse the CallToolResult content array",
    "Handle errors, timeouts, and process crashes",
    "Manage async request/response correlation by ID",
]
for b in manual:
    add_para(tf, "✗  " + b, size=12, color=C_RED)

# Right — What McpClient gives you
add_rect(sl, 6.5, 1.45, 6.53, 5.7, fill=C_WHITE)
txb2 = sl.shapes.add_textbox(Inches(6.65), Inches(1.55), Inches(6.23), Inches(5.5))
tf2 = txb2.text_frame; tf2.word_wrap = True
add_para(tf2, "With McpClient — 3 lines:", size=16, bold=True, color=C_GREEN)
easy = [
    "McpClientFactory.CreateAsync(transport)",
    "client.ListToolsAsync()",
    "client.CallToolAsync(name, args)",
    "",
    "McpClient handles everything:",
    "✓  Process spawn & pipe management",
    "✓  JSON-RPC 2.0 framing",
    "✓  Handshake & capability negotiation",
    "✓  Tool schema discovery",
    "✓  Request correlation & async",
    "✓  Error handling & reconnection",
]
for b in easy:
    clr = C_GREEN if b.startswith("✓") else (C_BLUE if b.startswith("McpClient") else C_DARK)
    bold = b.startswith("McpClient handles")
    add_para(tf2, b, size=12, color=clr, bold=bold)

add_rect(sl, 6.2, 1.45, 0.08, 5.7, fill=C_MGRAY)

badge(sl, "Key Insight", 0.35, 7.1, w=1.4, h=0.28, bg=C_BLUE)
add_text(sl,
         "McpServer speaks MCP/JSON-RPC, not HTTP REST. "
         "McpClient is the translation layer every caller needs.",
         1.9, 7.07, 11.0, 0.3, size=12, color=C_DARK, italic=True)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 9 — Why we need McpClient
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "Why Do We Need McpClient?",
             "The client library is the bridge between your app and the MCP protocol")

panels = [
    (0.3,  1.45, 3.0, 5.7, C_BLUE,  "Connection\nManagement", [
        "Spawns server process",
        "Opens stdin/stdout pipes",
        "Sends initialize handshake",
        "Keeps connection alive",
        "Handles reconnection",
    ]),
    (3.5,  1.45, 3.0, 5.7, C_TEAL,  "Tool Discovery", [
        "Calls tools/list RPC",
        "Returns typed McpClientTool list",
        "Exposes name + description",
        "Exposes input JSON schema",
        "No hardcoding of tool names",
    ]),
    (6.7,  1.45, 3.0, 5.7, C_DARK,  "Tool Invocation", [
        "Calls tools/call RPC",
        "Serialises parameters",
        "Correlates async response",
        "Returns CallToolResult",
        "Surfaces IsError flag",
    ]),
    (9.9,  1.45, 3.13, 5.7, rgb(0x1A,0x5C,0x8C), "Protocol\nAbstraction", [
        "JSON-RPC 2.0 framing",
        "Message ID tracking",
        "Content-Length headers",
        "Stdio line buffering",
        "Future: HTTP/SSE/WS",
    ]),
]

for bx, by, bw, bh, color, title, items in panels:
    add_rect(sl, bx, by, bw, bh, fill=color)
    add_text(sl, title, bx+0.1, by+0.1, bw-0.2, 0.6,
             size=15, bold=True, color=C_WHITE)
    add_rect(sl, bx, by+0.68, bw, 0.04, fill=C_AMBER)
    txb = sl.shapes.add_textbox(Inches(bx+0.15), Inches(by+0.8),
                                 Inches(bw-0.3), Inches(bh-1.0))
    tf = txb.text_frame; tf.word_wrap = True
    for item in items:
        p = tf.add_paragraph() if items.index(item) > 0 else tf.paragraphs[0]
        r = p.add_run(); r.text = "• " + item
        r.font.size = Pt(13); r.font.color.rgb = C_MGRAY

add_rect(sl, 0.3, 7.0, 12.73, 0.38, fill=C_BLUE)
add_text(sl,
         "In our demo:  MathMcpClient.cs  wraps McpClientFactory + CallToolAsync "
         "into a clean typed interface that CallerApp and McpDemoClient both use.",
         0.45, 7.03, 12.43, 0.32, size=12, bold=False, color=C_WHITE)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 10 — How Kiro calls McpServer directly
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "How AWS Kiro Calls McpServer Directly",
             "Kiro has a built-in MCP client — no McpDemoClient needed")

add_rect(sl, 0.3, 1.45, 7.8, 5.7, fill=C_WHITE)
txb = sl.shapes.add_textbox(Inches(0.45), Inches(1.55), Inches(7.5), Inches(5.5))
tf = txb.text_frame; tf.word_wrap = True
add_para(tf, "How it works — step by step:", size=16, bold=True, color=C_BLUE)
steps = [
    ("1", "You open the repo in Kiro IDE"),
    ("2", "Kiro reads  .kiro/mcp.json  at startup"),
    ("3", "Kiro spawns  dotnet run --project McpDemoServer/  as a child process"),
    ("4", "Kiro's built-in MCP client sends  initialize  handshake over stdio"),
    ("5", "McpDemoServer responds with its capabilities (7 math tools)"),
    ("6", "Kiro registers these tools in its LLM context"),
    ("7", "You type: 'What is sin(30) + cos(60)? use math-calculator tools'"),
    ("8", "Kiro's LLM decides to call  sin(30)  →  0.5  and  cos(60)  →  0.5"),
    ("9", "Kiro calls tools/call  sin  { degrees: 30 }  on the server"),
    ("10","Server returns 0.5, Kiro feeds result back to LLM, LLM answers: 1.0"),
]
for num, step in steps:
    p = tf.add_paragraph() if num != "1" else tf.paragraphs[0]
    p.space_before = Pt(2)
    r = p.add_run()
    r.text = f"  {num.rjust(2)}.  {step}"
    r.font.size = Pt(13)
    r.font.color.rgb = C_DARK
    r.font.bold = (num in ("2","7","9","10"))

add_rect(sl, 8.3, 1.45, 4.73, 5.7, fill=C_DARK)
txb2 = sl.shapes.add_textbox(Inches(8.45), Inches(1.55), Inches(4.43), Inches(5.5))
tf2 = txb2.text_frame; tf2.word_wrap = True
add_para(tf2, ".kiro/mcp.json", size=15, bold=True, color=C_AMBER)
add_para(tf2, "", size=6)
cfg_lines = [
    '{',
    '  "mcpServers": {',
    '    "math-calculator": {',
    '      "command": "dotnet",',
    '      "args": [',
    '        "run",',
    '        "--project",',
    '        "${workspaceFolder}/McpDemo',
    '          Server/McpDemoServer.csproj",',
    '        "--no-build"',
    '      ],',
    '      "env": {',
    '        "DOTNET_ENVIRONMENT":',
    '          "Production"',
    '      }',
    '    }',
    '  }',
    '}',
]
for line in cfg_lines:
    add_para(tf2, line, size=11, color=C_TEAL, italic=False)

add_rect(sl, 0.3, 7.0, 12.73, 0.38, fill=C_TEAL)
add_text(sl,
         "Key insight: Kiro IS the McpClient. "
         "It replaces McpDemoClient entirely for LLM-driven interactions.",
         0.45, 7.03, 12.43, 0.32, size=12, bold=True, color=C_WHITE)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 11 — MCP Communication Protocols
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "MCP Communication Protocols",
             "Three transport options — choose based on where your server runs")

protos = [
    (C_BLUE,  "stdio",
     "Standard Input / Output",
     [
         "Default for local tools",
         "Client spawns server as child process",
         "JSON-RPC messages over stdin/stdout",
         "Newline-delimited JSON framing",
         "No port management needed",
         "Works natively with Kiro, Claude Desktop",
         "Used in our demo",
     ],
     "Best for: Local tools, IDE plugins, CLI apps"),
    (C_TEAL,  "HTTP + SSE",
     "HTTP with Server-Sent Events",
     [
         "Server runs as HTTP service",
         "Client POSTs requests to /message endpoint",
         "Server streams responses via SSE /sse endpoint",
         "Supports remote/cloud-hosted servers",
         "Enables multiple clients to one server",
         "Needs port & network management",
         "Better for shared/remote tools",
     ],
     "Best for: Remote servers, multi-client, cloud"),
    (C_DARK,  "WebSocket",
     "Bidirectional WebSocket",
     [
         "Full duplex communication",
         "Both client and server can initiate messages",
         "Lower latency than SSE",
         "Good for streaming tool results",
         "Requires WebSocket-aware infrastructure",
         "Less common in current MCP ecosystem",
         "Future transport for advanced scenarios",
     ],
     "Best for: Streaming, low-latency, bidirectional"),
]

for i, (color, tag, subtitle, bullets, note) in enumerate(protos):
    x = 0.3 + i * 4.35
    add_rect(sl, x, 1.45, 4.1, 0.5, fill=color)
    add_text(sl, tag, x+0.1, 1.48, 2.5, 0.28,
             size=20, bold=True, color=C_WHITE)
    add_text(sl, subtitle, x+0.1, 1.75, 3.9, 0.2,
             size=11, color=C_MGRAY)
    add_rect(sl, x, 1.95, 4.1, 4.4, fill=C_WHITE)
    txb = sl.shapes.add_textbox(Inches(x+0.15), Inches(2.0),
                                 Inches(3.8), Inches(4.2))
    tf = txb.text_frame; tf.word_wrap = True
    for b in bullets:
        p = tf.add_paragraph() if bullets.index(b) > 0 else tf.paragraphs[0]
        r = p.add_run(); r.text = "▸  " + b
        r.font.size = Pt(12); r.font.color.rgb = C_DARK
    add_rect(sl, x, 6.35, 4.1, 0.5, fill=color)
    add_text(sl, note, x+0.1, 6.37, 3.9, 0.46,
             size=11, bold=True, color=C_WHITE)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 12 — Languages / Runtimes
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "Languages & Runtimes for MCP Server",
             "Official SDKs and community implementations")

langs = [
    (".NET / C#",      "ModelContextProtocol NuGet\n(Microsoft official)",  C_BLUE,   "Our demo ✓"),
    ("Python",         "mcp PyPI package\n(Anthropic official)",             C_TEAL,   "Most examples"),
    ("TypeScript/JS",  "@modelcontextprotocol/sdk\n(Anthropic official)",   C_DARK,   "Node.js runtime"),
    ("Java",           "mcp-java-sdk\n(Community / Spring AI)",             C_AMBER,  "Enterprise"),
    ("Kotlin",         "mcp-kotlin-sdk\n(Community)",                       rgb(0x7B,0x1F,0xA2), "JVM"),
    ("Go",             "mark3labs/mcp-go\n(Community)",                     rgb(0x00,0x6D,0x77), "Cloud native"),
    ("Swift",          "swift-sdk (Community)\nApple platforms",            rgb(0x0A,0x66,0xC2), "macOS/iOS"),
    ("Ruby",           "mcp-rb gem\n(Community)",                           rgb(0xB8,0x1C,0x0E), "Rails apps"),
]

for i, (lang, pkg, color, note) in enumerate(langs):
    row, col = divmod(i, 4)
    x = 0.3 + col * 3.25
    y = 1.5 + row * 2.8
    add_rect(sl, x, y, 3.1, 2.55, fill=C_WHITE)
    add_rect(sl, x, y, 3.1, 0.45, fill=color)
    add_text(sl, lang, x+0.1, y+0.06, 2.9, 0.34,
             size=15, bold=True, color=C_WHITE)
    add_text(sl, pkg, x+0.1, y+0.5, 2.9, 0.75,
             size=12, color=C_DARK)
    add_rect(sl, x, y+1.3, 3.1, 0.04, fill=C_MGRAY)
    add_rect(sl, x, y+2.15, 3.1, 0.35, fill=C_LGRAY)
    add_text(sl, note, x+0.1, y+2.17, 2.9, 0.3,
             size=11, bold=True, color=color)

add_rect(sl, 0.3, 7.05, 12.73, 0.35, fill=C_BLUE)
add_text(sl,
         "Any language that can spawn a process and read/write JSON to stdin/stdout can implement an MCP server — "
         "even without an official SDK.",
         0.45, 7.07, 12.43, 0.3, size=12, color=C_WHITE)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 13 — MCP Server Q&A
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "MCP Server — Common Q&A",
             "Frequently asked questions about building and running MCP servers")

qas = [
    ("Can a server expose multiple tools?",
     "Yes — unlimited. Each tool has a unique name, description, and JSON Schema input. "
     "Our server exposes 7 (add, subtract, multiply, divide, sin, cos, tan)."),
    ("How does the client know what tools exist?",
     "The client sends a 'tools/list' JSON-RPC request. The server responds with the full "
     "list of tool names, descriptions, and input schemas — fully dynamic, no hardcoding."),
    ("Can a server expose resources and prompts too?",
     "Yes. MCP servers can expose: Tools (callable functions), Resources (files/data the LLM "
     "can read), and Prompts (reusable prompt templates). Our demo uses tools only."),
    ("What happens if the server crashes?",
     "The MCP client detects the broken pipe and raises an exception. The caller must handle "
     "reconnection. The ModelContextProtocol SDK provides connection lifecycle events."),
    ("Can the server be async / long-running?",
     "Yes. Tool methods can be async (Task<T>) and can do I/O, database calls, or HTTP requests. "
     "Long tasks should use streaming responses or progress notifications."),
    ("How do I secure my MCP server?",
     "For stdio: OS-level process security. For HTTP: OAuth2 / API keys / mTLS. The MCP spec "
     "defines an Authorization extension for HTTP+SSE servers."),
]

for i, (q, a) in enumerate(qas):
    row, col = divmod(i, 2)
    x = 0.3 + col * 6.5
    y = 1.48 + row * 1.85
    add_rect(sl, x, y, 6.2, 1.72, fill=C_WHITE)
    add_rect(sl, x, y, 0.06, 1.72, fill=C_TEAL)
    add_text(sl, "Q: " + q, x+0.15, y+0.08, 5.95, 0.38,
             size=13, bold=True, color=C_BLUE)
    add_text(sl, "A: " + a, x+0.15, y+0.5, 5.95, 1.1,
             size=12, color=C_DARK, wrap=True)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 14 — MCP Client Q&A
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "MCP Client — Common Q&A",
             "Frequently asked questions about using the MCP client library")

qas = [
    ("Can one client connect to multiple MCP servers?",
     "Yes. Create multiple McpClientFactory instances, one per server. Each manages its own "
     "process/connection. In AI IDEs like Kiro, multiple servers are listed in mcp.json."),
    ("Is the McpClient connection persistent?",
     "Yes. Once connected, the stdio channel stays open. The server process keeps running "
     "until explicitly disposed or the host process exits. Use 'await using' for cleanup."),
    ("Can the client stream results from a tool?",
     "With HTTP+SSE transport, yes. With stdio, results arrive as a single CallToolResult "
     "message. For long-running tasks, use MCP progress notifications."),
    ("What does CallToolResult.IsError mean?",
     "When true, the tool execution had a logical error (e.g. divide by zero) but the MCP "
     "layer succeeded. Content still contains the error message — the LLM can explain it."),
    ("How does the client pass tool arguments?",
     "As IReadOnlyDictionary<string,object?> where values are JsonElement instances. "
     "The SDK serialises these to the JSON params field in the JSON-RPC request."),
    ("What if the server doesn't support a tool version?",
     "MCP supports capability negotiation during initialize. If a capability isn't listed "
     "in the server's response, the client should not call methods requiring it."),
]

for i, (q, a) in enumerate(qas):
    row, col = divmod(i, 2)
    x = 0.3 + col * 6.5
    y = 1.48 + row * 1.85
    add_rect(sl, x, y, 6.2, 1.72, fill=C_WHITE)
    add_rect(sl, x, y, 0.06, 1.72, fill=C_BLUE)
    add_text(sl, "Q: " + q, x+0.15, y+0.08, 5.95, 0.38,
             size=13, bold=True, color=C_TEAL)
    add_text(sl, "A: " + a, x+0.15, y+0.5, 5.95, 1.1,
             size=12, color=C_DARK, wrap=True)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 15 — AWS Kiro MCP Integration Q&A
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
slide_bg(sl)
slide_header(sl, "AWS Kiro + MCP Integration — Q&A",
             "How Kiro discovers, starts, and uses your MCP server during AI interactions")

qas = [
    ("Where does Kiro look for MCP config?",
     ".kiro/mcp.json in the workspace root is auto-detected. You can also configure global "
     "servers in Kiro Settings → MCP Servers for tools used across all projects."),
    ("Does Kiro start the server on every prompt?",
     "No. Kiro starts configured MCP servers when the workspace opens and keeps them running. "
     "Tools are available instantly for every chat prompt without restarting."),
    ("How does Kiro decide which tool to call?",
     "The LLM receives all tool names + descriptions in its context. Based on your prompt, "
     "the model decides which tool(s) to call, runs them, and uses the results in its answer."),
    ("Can I see which MCP tools Kiro is calling?",
     "Yes. Kiro shows tool invocations inline in the chat panel — you can see the tool name, "
     "arguments sent, and result returned before the final LLM response."),
    ("What if I change the MCP server code?",
     "Rebuild the server (dotnet build McpDemoServer/) and restart the Kiro workspace "
     "(or use the 'Reload MCP Servers' command). New tools appear automatically."),
    ("Can Kiro use remote MCP servers (not local)?",
     "Yes. Use HTTP+SSE transport in mcp.json with a 'url' field instead of 'command'. "
     "This lets you point Kiro at a cloud-hosted MCP service."),
    ("What LLM does Kiro use with MCP tools?",
     "Kiro uses Amazon Bedrock models (Claude, Amazon Nova, etc.). All MCP tool calls "
     "flow through Kiro's LLM layer using Bedrock's function-calling capability."),
    ("Are there limits on MCP tool count in Kiro?",
     "No hard limit is documented. In practice, each tool adds to the LLM context window "
     "via its schema. Keep tool descriptions concise for best performance."),
]

for i, (q, a) in enumerate(qas):
    row, col = divmod(i, 2)
    x = 0.3 + col * 6.5
    y = 1.45 + row * 1.48
    add_rect(sl, x, y, 6.2, 1.35, fill=C_WHITE)
    add_rect(sl, x, y, 0.06, 1.35, fill=rgb(0x7D,0x3C,0x00))
    add_text(sl, "Q: " + q, x+0.15, y+0.05, 5.95, 0.32,
             size=12, bold=True, color=rgb(0x7D,0x3C,0x00))
    add_text(sl, "A: " + a, x+0.15, y+0.38, 5.95, 0.9,
             size=11, color=C_DARK, wrap=True)

# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 16 — Key Takeaways
# ═══════════════════════════════════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
add_rect(sl, 0, 0, 13.33, 7.5, fill=C_DARK)
add_rect(sl, 0, 0, 13.33, 0.08, fill=C_TEAL)
add_rect(sl, 0, 7.42, 13.33, 0.08, fill=C_AMBER)

add_text(sl, "Key Takeaways", 0.5, 0.2, 12.33, 0.8,
         size=34, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
add_rect(sl, 3.5, 1.05, 6.33, 0.05, fill=C_TEAL)

takeaways = [
    (C_BLUE,  "API",
     "Use APIs when software systems need to communicate — REST for web, gRPC for performance."),
    (C_TEAL,  "MCP",
     "Use MCP when AI/LLMs need to call tools — it's the standard that makes tools discoverable."),
    (rgb(0x7D,0x3C,0x00), "A2A",
     "Use A2A when AI agents need to delegate tasks to other agents in multi-agent workflows."),
    (C_BLUE,  "McpClient",
     "Always use a client library — it handles JSON-RPC, handshakes, and process management."),
    (C_TEAL,  "Kiro",
     "Kiro has a built-in MCP client — just add .kiro/mcp.json and your tools appear in chat."),
    (C_AMBER, "Transport",
     "Use stdio for local tools (our demo), HTTP+SSE for remote/cloud MCP servers."),
]

for i, (color, tag, text) in enumerate(takeaways):
    row, col = divmod(i, 2)
    x = 0.4 + col * 6.4
    y = 1.3 + row * 1.9
    add_rect(sl, x, y, 6.1, 1.72, fill=rgb(0x1A,0x2A,0x38))
    add_rect(sl, x, y, 0.08, 1.72, fill=color)
    badge(sl, tag, x+0.2, y+0.12, w=1.4, h=0.3, bg=color, fg=C_WHITE, size=12)
    add_text(sl, text, x+0.2, y+0.55, 5.7, 1.0,
             size=13, color=C_MGRAY, wrap=True)

add_text(sl, "github.com/muralidharand/mcp-demo-csharp",
         0, 7.15, 13.33, 0.3, size=12, color=C_MGRAY,
         align=PP_ALIGN.CENTER, italic=True)

# ── Save ───────────────────────────────────────────────────────────────────
out = "/home/user/mcp-demo-csharp/MCP_Presentation.pptx"
prs.save(out)
print(f"Saved: {out}")
print(f"Slides: {len(prs.slides)}")
