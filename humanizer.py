#!/usr/bin/env python3
"""
humanizer: rewrite long-form writing so it sounds like you, and save it as a Word document.

Easiest way to use it
  python humanizer.py                 guided menu: pick a file, get a .docx back
  python humanizer.py mydraft.docx    humanize one file straight away
  (Windows: double-click run.bat, or drag a file onto it)

Commands, for scripting
  profile   Learn your style from your own writing samples (errors in them are not copied).
  rewrite   Rewrite a draft in your voice, chunk by chunk, with a check-and-revise loop,
            then a final grammar and expression pass.
  proofread Correct grammar and expression only, keeping your own wording.
  check     Score any text for common AI tells and compare it to your profile.

Reads .docx, .pdf, .txt and .md. Writes .docx (and/or .md).
"""
import argparse
import json
import os
import random
import re
import statistics
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
SAMPLES_DIR = HERE / "samples"
DRAFTS_DIR = HERE / "drafts"
OUTPUT_DIR = HERE / "output"
DEFAULT_PROFILE = HERE / "profile.json"
SUPPORTED = (".docx", ".pdf", ".txt", ".md")

try:  # load ANTHROPIC_API_KEY etc. from a .env file next to the script, if present
    from dotenv import load_dotenv
    load_dotenv(HERE / ".env")
    load_dotenv()
except ImportError:
    pass

MODEL = os.environ.get("HUMANIZER_MODEL", "claude-sonnet-5-5")
# Which standard the output is corrected to (spelling and usage), e.g. "British English", "American English".
ENGLISH = os.environ.get("HUMANIZER_ENGLISH", "British English")

# How deeply a rewrite changes the draft: light, medium or strong.
STRENGTHS = ("light", "medium", "strong")
STRENGTH_HELP = {
    "light": "fix AI patterns and errors only; keep sentences that already read well",
    "medium": "reword most sentences, same points in the same order",
    "strong": "rewrite each paragraph afresh in your voice (facts, quotes, headings kept)",
}
STRENGTH = os.environ.get("HUMANIZER_STRENGTH", "medium").strip().lower() or "medium"
if STRENGTH not in STRENGTHS:
    print(f"  ! HUMANIZER_STRENGTH={STRENGTH!r} isn't one of {', '.join(STRENGTHS)}; using medium",
          file=sys.stderr)
    STRENGTH = "medium"

# What counts as a real error versus a deliberate style choice. Shared by every prompt.
ERROR_POLICY = f"""Correctness standard: {ENGLISH}.
Real errors (always fix, never imitate): wrong grammar, subject-verb agreement, wrong or mixed
tenses, missing or wrong articles, wrong prepositions, wrong word or wrong word form, misspellings,
inconsistent spelling standard, run-on sentences and comma splices, missing or misused punctuation,
wrong capitalisation, dangling or misplaced modifiers, unclear pronoun references, redundant words
(e.g. "return back", "reason is because"), and awkward or unclear expressions that a careful reader
would stumble over.
Deliberate style (keep): contractions, starting a sentence with And/But/So, short fragments used for
emphasis, rhetorical questions, informal or conversational tone, humour, asides in parentheses,
regional words and idioms that are correct and meaningful in context."""

# --------------------------------------------------------------------------
# AI-tell detection
# --------------------------------------------------------------------------

# (label, regex). Word-form variants are folded into one pattern.
TELL_WORDS = [
    ("delve", r"\bdelv(?:e|es|ed|ing)\b"),
    ("tapestry", r"\btapestr(?:y|ies)\b"),
    ("testament", r"\btestament\b"),
    ("landscape", r"\blandscapes?\b"),
    ("realm", r"\brealms?\b"),
    ("crucial", r"\bcrucial(?:ly)?\b"),
    ("pivotal", r"\bpivotal\b"),
    ("intricate", r"\bintricat(?:e|ely|acies)\b"),
    ("multifaceted", r"\bmultifaceted\b"),
    ("nuanced", r"\bnuanced?\b"),
    ("seamless", r"\bseamless(?:ly)?\b"),
    ("robust", r"\brobust\b"),
    ("leverage", r"\bleverag(?:e|es|ed|ing)\b"),
    ("foster", r"\bfoster(?:s|ed|ing)?\b"),
    ("underscore", r"\bunderscor(?:e|es|ed|ing)\b"),
    ("showcase", r"\bshowcas(?:e|es|ed|ing)\b"),
    ("navigate", r"\bnavigat(?:e|es|ed|ing)\b"),
    ("embark", r"\bembark(?:s|ed|ing)?\b"),
    ("elevate", r"\belevat(?:e|es|ed|ing)\b"),
    ("unlock", r"\bunlock(?:s|ed|ing)?\b"),
    ("harness", r"\bharness(?:es|ed|ing)?\b"),
    ("vibrant", r"\bvibrant\b"),
    ("bustling", r"\bbustling\b"),
    ("ever-evolving", r"\bever-(?:evolving|changing)\b"),
    ("holistic", r"\bholistic\b"),
    ("paramount", r"\bparamount\b"),
    ("meticulous", r"\bmeticulous(?:ly)?\b"),
    ("furthermore", r"\bfurthermore\b"),
    ("moreover", r"\bmoreover\b"),
    ("additionally", r"\badditionally\b"),
    ("notably", r"\bnotably\b"),
    ("ultimately", r"\bultimately\b"),
    ("comprehensive", r"\bcomprehensive\b"),
    ("myriad", r"\bmyriad\b"),
    ("profound", r"\bprofound(?:ly)?\b"),
    ("resonate", r"\bresonat(?:e|es|ed|ing)\b"),
    ("transformative", r"\btransformative\b"),
]

TELL_PHRASES = [
    ("it's important to note", r"\bit(?:'s| is) (?:important|worth|crucial) (?:to note|noting|to remember)\b"),
    ("in today's ... world", r"\bin today's (?:\w+[- ]){0,2}(?:world|age|era|landscape)\b"),
    ("not only ... but also", r"\bnot only\b[^.!?]{1,80}\bbut also\b"),
    ("it's not X, it's Y", r"\bit(?:'s| is) not (?:just |only |merely )?(?:about )?[^.!?,]{1,40}[,;—-]+ ?it(?:'s| is)\b"),
    ("plays a key role", r"\bplays? an? (?:crucial|vital|key|pivotal|significant|important) role\b"),
    ("a testament to", r"\ba testament to\b"),
    ("whether you're", r"\bwhether you(?:'re| are)\b"),
    ("let's dive in", r"\blet'?s (?:dive|delve|explore|unpack)\b"),
    ("in the realm of", r"\bin the realm of\b"),
    ("in conclusion", r"\bin (?:conclusion|summary)\b|\bto sum up\b|\boverall,"),
    ("at its core", r"\bat (?:its|their) core\b"),
    ("the world of", r"\bthe (?:world|realm) of\b"),
    ("stands as", r"\bstands? as an?\b"),
    ("serves as", r"\bserves? as an?\b"),
    ("a rich ...", r"\ba rich (?:history|tapestry|heritage|array)\b"),
]

TRANSITIONS = r"^(?:however|moreover|furthermore|additionally|consequently|ultimately|overall|thus|therefore|in addition|as a result|notably)\b"


# --------------------------------------------------------------------------
# Reading documents (.docx, .pdf, .txt, .md) into light markdown
# --------------------------------------------------------------------------

def _need(module, pip_name):
    try:
        return __import__(module)
    except ImportError:
        sys.exit(f"Missing dependency: run  pip install -r requirements.txt  (needs {pip_name})")


def _runs_to_md(paragraph):
    """Keep bold/italic from a Word paragraph as **bold** / *italic*."""
    groups = []
    for r in paragraph.runs:
        key = (bool(r.bold), bool(r.italic))
        if groups and groups[-1][0] == key:
            groups[-1][1].append(r.text)
        else:
            groups.append((key, [r.text]))
    out = []
    for (b, i), parts in groups:
        t = "".join(parts)
        core = t.strip()
        if not core or not (b or i):
            out.append(t)
            continue
        mark = "***" if b and i else "**" if b else "*"
        lead, trail = t[:len(t) - len(t.lstrip())], t[len(t.rstrip()):]
        out.append(f"{lead}{mark}{core}{mark}{trail}")
    text = "".join(out)
    return text if text.strip() else paragraph.text


def docx_to_text(path):
    docx = _need("docx", "python-docx")
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    d = docx.Document(str(path))
    out = []
    for child in d.element.body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            p = Paragraph(child, d)
            text = _runs_to_md(p).strip()
            if not text:
                continue
            style = (p.style.name if p.style is not None else "") or ""
            m = re.match(r"Heading (\d)", style)
            has_num = child.find(".//{*}numPr") is not None
            if style == "Title":
                out.append("# " + p.text.strip())
            elif m:
                out.append("#" * min(int(m.group(1)), 6) + " " + p.text.strip())
            elif "List Number" in style:
                out.append("1. " + text)
            elif "List" in style or has_num:
                out.append("- " + text)
            elif style in ("Quote", "Intense Quote"):
                out.append("> " + text)
            else:
                out.append(text)
        elif tag == "tbl":  # tables: keep the text so nothing is lost
            for row in Table(child, d).rows:
                cells = [c.text.strip() for c in row.cells]
                if any(cells):
                    out.append(" | ".join(cells))
    # lists: keep consecutive list items together, everything else as paragraphs
    md = []
    for i, line in enumerate(out):
        is_item = bool(re.match(r"(?:- |1\. )", line))
        prev_item = i > 0 and bool(re.match(r"(?:- |1\. )", out[i - 1]))
        md.append(("\n" if is_item and prev_item else "\n\n") + line if md else line)
    return "".join(md)


def pdf_to_text(path):
    pypdf = _need("pypdf", "pypdf")
    reader = pypdf.PdfReader(str(path))
    lines = []
    for page in reader.pages:
        lines += (page.extract_text() or "").splitlines()
    clean = [l.strip() for l in lines]
    lengths = sorted(len(l) for l in clean if l)
    if not lengths:
        sys.exit(f"No text found in {path}. Is it a scanned PDF? Try a .docx or text version.")
    full = lengths[int(len(lengths) * 0.8)]
    paras, cur = [], []
    for s in clean:
        if not s:
            if cur:
                paras.append(" ".join(cur))
                cur = []
            continue
        if re.fullmatch(r"(?:page )?\d+(?: of \d+)?", s, re.I):
            continue  # page numbers
        cur.append(s)
        # a short line ending in punctuation usually ends a paragraph
        if re.search(r"[.!?:\"”’)]$", s) and len(s) < full * 0.85:
            paras.append(" ".join(cur))
            cur = []
    if cur:
        paras.append(" ".join(cur))
    return "\n\n".join(re.sub(r"(\w)- (\w)", r"\1\2", p) for p in paras)


def read_document(path):
    path = Path(path)
    ext = path.suffix.lower()
    if ext == ".docx":
        return docx_to_text(path)
    if ext == ".pdf":
        return pdf_to_text(path)
    if ext in (".txt", ".md"):
        return path.read_text(encoding="utf-8", errors="ignore")
    if ext == ".doc":
        sys.exit(f"{path.name} is an old .doc file. Open it in Word and 'Save As' .docx first.")
    sys.exit(f"Unsupported file type: {path.name}. Use .docx, .pdf, .txt or .md.")


# --------------------------------------------------------------------------
# Writing a Word document from light markdown
# --------------------------------------------------------------------------

INLINE_RE = re.compile(r"(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*\s][^*]*\*|`[^`]+`|\[[^\]]+\]\([^)]+\))")


def _add_inline(par, text):
    from docx.shared import Pt
    for tok in INLINE_RE.split(text):
        if not tok:
            continue
        if tok.startswith("***") and tok.endswith("***"):
            r = par.add_run(tok[3:-3]); r.bold = True; r.italic = True
        elif tok.startswith("**") and tok.endswith("**"):
            r = par.add_run(tok[2:-2]); r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = par.add_run(tok[1:-1]); r.italic = True
        elif tok.startswith("`") and tok.endswith("`"):
            r = par.add_run(tok[1:-1]); r.font.name = "Consolas"; r.font.size = Pt(10)
        elif tok.startswith("["):
            m = re.match(r"\[([^\]]+)\]\(([^)]+)\)", tok)
            par.add_run(f"{m.group(1)} ({m.group(2)})")
        else:
            par.add_run(tok)


def _set_font(style, name, size, bold=None, color=None):
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    style.font.name = name
    style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    if color:
        style.font.color.rgb = RGBColor.from_string(color)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        rfonts.attrib.pop(qn(attr), None)  # theme fonts would override ours
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), name)


def write_docx(md, out_path, title=None):
    docx = _need("docx", "python-docx")
    from docx.shared import Mm, Pt, Inches

    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)  # A4
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Inches(1))

    normal = doc.styles["Normal"]
    _set_font(normal, "Calibri", 11)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.15
    for lvl, size, before in ((1, 18, 18), (2, 14, 14), (3, 12, 12), (4, 11, 10)):
        h = doc.styles[f"Heading {lvl}"]
        _set_font(h, "Calibri", size, bold=True, color="1F1F1F")
        h.font.italic = False
        h.paragraph_format.space_before = Pt(before)
        h.paragraph_format.space_after = Pt(6)
        h.paragraph_format.keep_with_next = True
    _set_font(doc.styles["Title"], "Calibri", 24, bold=True, color="1F1F1F")
    if title:
        doc.core_properties.title = title

    lines = md.replace("\r\n", "\n").split("\n")
    buf, in_code, code = [], False, []
    # If the piece opens with a top-level heading and has more of them, the first is its title.
    content = [l.strip() for l in lines if l.strip()]
    h1s = [l for l in FENCE_RE.sub("", md).splitlines() if re.match(r"^#\s", l.strip())]
    title_line = content[0] if content and content[0].startswith("# ") and len(h1s) > 1 else None

    def flush():
        if buf:
            _add_inline(doc.add_paragraph(), " ".join(s.strip() for s in buf))
            buf.clear()

    for line in lines:
        if line.strip().startswith("```"):
            flush()
            if in_code:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Inches(0.3)
                for k, c in enumerate(code):
                    r = p.add_run(c)
                    r.font.name = "Consolas"; r.font.size = Pt(9.5)
                    if k < len(code) - 1:
                        r.add_break()
                code = []
            in_code = not in_code
            continue
        if in_code:
            code.append(line)
            continue
        s = line.strip()
        if not s:
            flush()
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            flush()
            text = re.sub(r"[*`]", "", m.group(2)).strip()
            if title_line is not None and s == title_line:
                doc.add_heading(text, level=0)
                title_line = None
            else:
                doc.add_heading(text, level=min(len(m.group(1)), 4))
            continue
        m = re.match(r"^[-*+]\s+(.*)$", s)
        if m:
            flush()
            _add_inline(doc.add_paragraph(style="List Bullet"), m.group(1))
            continue
        m = re.match(r"^\d+[.)]\s+(.*)$", s)
        if m:
            flush()
            _add_inline(doc.add_paragraph(style="List Number"), m.group(1))
            continue
        if s.startswith(">"):
            flush()
            _add_inline(doc.add_paragraph(style="Quote"), s.lstrip("> ").strip())
            continue
        if re.fullmatch(r"[-*_]{3,}", s):
            flush()
            continue
        buf.append(s)
    flush()
    if in_code and code:  # unterminated fence
        for c in code:
            doc.add_paragraph(c)
    doc.save(str(out_path))


# --------------------------------------------------------------------------
# Text utilities and metrics
# --------------------------------------------------------------------------

FENCE_RE = re.compile(r"```.*?```", re.S)


def prose_only(text):
    """Strip code blocks, markdown headings, list markers and emphasis for measuring."""
    text = FENCE_RE.sub(" ", text)
    lines = []
    for line in text.splitlines():
        if line.lstrip().startswith("#"):
            continue
        line = re.sub(r"^\s*(?:[-*+>]|\d+[.)])\s+", "", line)
        lines.append(re.sub(r"\*{1,3}", "", line))
    return "\n".join(lines)


def words(text):
    return re.findall(r"[A-Za-z']+", text)


def sentences(text):
    text = re.sub(r"\s+", " ", text).strip()
    if not text:
        return []
    parts = re.split(r"(?<=[.!?])[\"')\]”’]*\s+(?=[\"'(\[“‘]?[A-Z0-9])", text)
    return [p for p in parts if len(words(p)) > 0]


def paragraphs(text):
    return [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]


def mattr(ws, window=50):
    """Moving-average type-token ratio: vocabulary range that ignores length."""
    ws = [w.lower() for w in ws]
    if len(ws) < window:
        return len(set(ws)) / max(len(ws), 1)
    vals = [len(set(ws[i:i + window])) / window for i in range(len(ws) - window + 1)]
    return sum(vals) / len(vals)


def find_tells(text, allow=()):
    """Return {label: count} of AI tells, skipping words the writer really uses."""
    low = text.lower().replace("’", "'")
    hits = {}
    for label, pat in TELL_WORDS + TELL_PHRASES:
        if label in allow:
            continue
        n = len(re.findall(pat, low))
        if n:
            hits[label] = n
    return hits


def metrics(text):
    body = prose_only(text)
    ws = words(body)
    n = max(len(ws), 1)
    sl = [len(words(s)) for s in sentences(body)]
    paras = paragraphs(body)
    pl = [len(words(p)) for p in paras]
    mean = statistics.mean(sl) if sl else 0
    sd = statistics.pstdev(sl) if len(sl) > 1 else 0
    triads = len(re.findall(r"\b\w+(?: \w+)?, \w+(?: \w+)?,? and \w+", body))
    trans_starts = sum(1 for p in paras if re.match(TRANSITIONS, p, re.I))
    tells = find_tells(body)
    return {
        "words": len(ws),
        "sentences": len(sl),
        "sent_len_mean": round(mean, 1),
        "sent_len_sd": round(sd, 1),
        "sent_len_cv": round(sd / mean, 2) if mean else 0,
        "short_sent_pct": round(100 * sum(1 for x in sl if x <= 8) / max(len(sl), 1), 1),
        "long_sent_pct": round(100 * sum(1 for x in sl if x >= 30) / max(len(sl), 1), 1),
        "para_len_mean": round(statistics.mean(pl), 1) if pl else 0,
        "vocab_mattr": round(mattr(ws), 3),
        "em_dash_per_1k": round(1000 * (body.count("—") + body.count(" -- ")) / n, 2),
        "semicolon_per_1k": round(1000 * body.count(";") / n, 2),
        "question_per_1k": round(1000 * body.count("?") / n, 2),
        "triads_per_1k": round(1000 * triads / n, 2),
        "transition_para_pct": round(100 * trans_starts / max(len(paras), 1), 1),
        "tells_per_1k": round(1000 * sum(tells.values()) / n, 2),
    }


# --------------------------------------------------------------------------
# LLM
# --------------------------------------------------------------------------

def llm(system, user, max_tokens=8000):
    anthropic = _need("anthropic", "anthropic")
    if not os.environ.get("ANTHROPIC_API_KEY"):
        sys.exit("No API key found. Put ANTHROPIC_API_KEY in the .env file next to humanizer.py.")
    client = anthropic.Anthropic()
    for attempt in range(4):
        try:
            r = client.messages.create(
                model=MODEL,
                max_tokens=max_tokens,
                system=system,
                messages=[{"role": "user", "content": user}],
            )
            return "".join(b.text for b in r.content if b.type == "text").strip()
        except anthropic.AuthenticationError:
            sys.exit("Your API key was rejected. Check ANTHROPIC_API_KEY in .env.")
        except Exception as e:  # rate limits, overloads, network blips
            if attempt == 3:
                raise
            wait = 2 ** (attempt + 1)
            print(f"  ! API error ({e.__class__.__name__}); retrying in {wait}s", file=sys.stderr)
            time.sleep(wait)


# --------------------------------------------------------------------------
# Proofreading
# --------------------------------------------------------------------------

PROOFREAD_SYSTEM = (
    "You are a meticulous copy editor. You correct errors with the smallest change that makes "
    "the text right, and you protect the writer's voice.\n\n" + ERROR_POLICY + "\n\n"
    "Rules:\n"
    "- Fix every real error. When an expression is unclear or awkward, rephrase only that part, "
    "keeping the writer's words where you can.\n"
    "- Do not change meaning, facts, numbers, names, quotes, tone, or paragraph structure.\n"
    "- Do not 'improve' correct sentences, add new content, or make the text more formal.\n"
    "- Do not introduce stock AI words (delve, crucial, pivotal, landscape, robust, foster, "
    "furthermore, moreover...) or em dashes.\n"
    "- Keep markdown (headings, lists, **bold**, *italic*) and any [[CODE_n]] placeholder exactly.\n"
    "- Output only the corrected text, with no notes."
)


def proofread_text(text):
    """Correct grammar and expression errors in one chunk, keeping code blocks untouched."""
    masked, blocks = protect_code(text)
    if not words(re.sub(r"\[\[CODE_\d+\]\]", "", masked)):
        return text
    fixed = llm(PROOFREAD_SYSTEM, f"Correct this text:\n<text>\n{masked}\n</text>")
    fixed = re.sub(r"^\s*<text>\s*|\s*</text>\s*$", "", fixed)
    for j in range(len(blocks)):
        if f"[[CODE_{j}]]" not in fixed:
            fixed += f"\n\n[[CODE_{j}]]"
    return restore_code(fixed, blocks)


def proofread_paragraphs(paras):
    """Proofread a list of paragraphs in one call; fall back to originals if the reply is malformed."""
    reply = llm(
        PROOFREAD_SYSTEM.replace("- Output only the corrected text, with no notes.",
                                 "- Output only a JSON array of strings."),
        "Correct each paragraph in this JSON array. Return a JSON array with exactly "
        f"{len(paras)} strings, in the same order.\n\n" + json.dumps(paras, ensure_ascii=False),
    )
    m = re.search(r"\[.*\]", reply, re.S)
    try:
        fixed = json.loads(m.group(0)) if m else None
    except json.JSONDecodeError:
        fixed = None
    if not isinstance(fixed, list) or len(fixed) != len(paras) or not all(isinstance(x, str) for x in fixed):
        print("  ! couldn't proofread the example paragraphs cleanly; keeping them as they are")
        return paras
    return fixed


def count_edits(before, after):
    """Roughly how many separate places changed, word by word."""
    import difflib
    sm = difflib.SequenceMatcher(a=words(before), b=words(after), autojunk=False)
    return sum(1 for op in sm.get_opcodes() if op[0] != "equal")


def wording_overlap(before, after):
    """(words kept in place, total words on both sides), comparing prose case-insensitively."""
    import difflib

    def norm(t):
        t = t.replace("’", "'").replace("‘", "'")
        return [w.lower() for w in words(prose_only(t))]

    a, b = norm(before), norm(after)
    sm = difflib.SequenceMatcher(a=a, b=b, autojunk=False)
    return sum(m.size for m in sm.get_matching_blocks()), len(a) + len(b)


# --------------------------------------------------------------------------
# Curly quotes
# --------------------------------------------------------------------------

CODE_SPAN_RE = re.compile(r"```.*?```|`[^`\n]+`", re.S)
# Words that start with an apostrophe, not an opening quote: '90s, 'em, 'tis, rock 'n' roll...
ELISION_RE = re.compile(r"\d0s\b|\d\d\b|em\b|tis\b|twas\b|til\b|n'", re.I)


def uses_curly_quotes(text):
    return bool(re.search("[“”‘’]", CODE_SPAN_RE.sub(" ", text)))


def curl_quotes(text):
    """Turn straight quotes and apostrophes into curly ones, leaving code blocks and inline code alone."""
    in_code = [False] * len(text)
    for m in CODE_SPAN_RE.finditer(text):
        in_code[m.start():m.end()] = [True] * (m.end() - m.start())
    chars = list(text)
    for i, ch in enumerate(chars):
        if in_code[i] or ch not in "\"'":
            continue
        j = i - 1
        while j >= 0 and chars[j] in "*_":  # look past markdown emphasis markers
            j -= 1
        prev = chars[j] if j >= 0 else "\n"
        nxt = text[i + 1] if i + 1 < len(text) else ""
        opens = (prev.isspace() or prev in "([{<“‘—–") and nxt != "" and not nxt.isspace()
        if ch == '"':
            chars[i] = "“" if opens else "”"
        else:
            chars[i] = "‘" if opens and not ELISION_RE.match(text, i + 1) else "’"
    return "".join(chars)


# --------------------------------------------------------------------------
# Profile
# --------------------------------------------------------------------------

def list_documents(folder):
    folder = Path(folder)
    if not folder.exists():
        return []
    return sorted(f for f in folder.rglob("*")
                  if f.is_file() and f.suffix.lower() in SUPPORTED
                  and f.stem.lower() != "readme" and not f.name.startswith(("~$", ".")))


def load_samples(paths):
    files = []
    for p in paths:
        p = Path(p)
        if p.is_dir():
            files += list_documents(p)
        elif p.is_file():
            files.append(p)
    if not files:
        sys.exit("No writing samples found. Put .docx, .pdf, .txt or .md files of your own "
                 f"writing in {SAMPLES_DIR}")
    out = []
    for f in files:
        print(f"  reading {f.name}")
        out.append((f.name, read_document(f)))
    return out


def build_profile(sample_paths, out_path, exemplar_words=2000):
    samples = load_samples(sample_paths)
    combined = "\n\n".join(t for _, t in samples)
    m = metrics(combined)
    print(f"Read {len(samples)} file(s), {m['words']:,} words.")
    if m["words"] < 3000:
        print("  Tip: 3,000+ words of your own writing gives a much better profile.")

    # Words from the tell list that you genuinely use are allowed in rewrites.
    allow = sorted(find_tells(prose_only(combined)))

    # Pick exemplar paragraphs: real prose, mid-length, spread across files.
    random.seed(7)
    paras = [p for _, t in samples for p in paragraphs(prose_only(t)) if 60 <= len(words(p)) <= 220]
    random.shuffle(paras)
    exemplars, total = [], 0
    for p in paras:
        if total + len(words(p)) <= exemplar_words:
            exemplars.append(p)
            total += len(words(p))

    excerpt = combined
    if len(excerpt.split()) > 15000:
        excerpt = " ".join(excerpt.split()[:15000])
    print("Analysing your style...")
    guide = llm(
        system=(
            "You are a forensic stylistician and an experienced editor. You describe how one "
            "specific person writes, precisely enough that another writer could imitate their "
            "voice convincingly, while writing correct English.\n\n" + ERROR_POLICY
        ),
        user=(
            "Below are writing samples by one person. Write a style guide for imitating them.\n\n"
            "IMPORTANT: the samples may contain grammar, spelling, punctuation and expression "
            "mistakes. Mistakes are NOT style. Describe only deliberate, correct habits of voice. "
            "Never describe an error as a quirk, and never quote an uncorrected error as an example "
            "of their style (correct it if you quote it).\n\n"
            "Cover, with concrete evidence and short quoted examples from the samples:\n"
            "- voice and stance (how they sound, how sure of themselves, how they address the reader)\n"
            "- sentence rhythm (length mix, fragments, how they start sentences)\n"
            "- paragraphing (length, how paragraphs open and end)\n"
            "- word choice (register, pet words and phrases, slang, dialect or regional usage, "
            "British vs American spelling)\n"
            "- punctuation habits (dashes, semicolons, parentheses, exclamation marks, contractions)\n"
            "- how they argue, explain, use examples, and transition between ideas\n"
            "- humour, asides, imperfections and quirks worth keeping\n"
            "- things they never do\n\n"
            "Finish with a separate section headed 'Recurring errors to fix (never imitate)': the "
            "mistakes this writer tends to make, each with a short wrong -> right example. Write "
            "'None found' if there are none.\n\n"
            "Be specific to this person; skip generic advice. Use bullet points. "
            "Keep it under 800 words.\n\n"
            f"<samples>\n{excerpt}\n</samples>"
        ),
        max_tokens=3500,
    )

    # The example paragraphs are shown to the model as "how this person writes", so they
    # must be error-free: proofread them with minimal edits before saving.
    if exemplars:
        print("Proofreading your example paragraphs so errors aren't copied...")
        fixed = proofread_paragraphs(exemplars)
        changed = sum(1 for a, b in zip(exemplars, fixed) if a.strip() != b.strip())
        print(f"  corrected {changed} of {len(exemplars)} example paragraph(s)")
        exemplars = fixed

    profile = {
        "english": ENGLISH,
        "model": MODEL,
        "source_files": [n for n, _ in samples],
        "metrics": m,
        "allowed_tells": allow,
        "style_guide": guide,
        "exemplars": exemplars,
    }
    Path(out_path).write_text(json.dumps(profile, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"Saved your voice profile to {out_path}")
    print(f"  sentence length {m['sent_len_mean']} avg, variation {m['sent_len_cv']}, "
          f"em dashes {m['em_dash_per_1k']}/1k words")
    if allow:
        print(f"  you use these 'AI-ish' words yourself, so they're allowed: {', '.join(allow)}")
    return profile


def load_profile(path, required=True):
    p = Path(path) if path else None
    if p is None or not p.exists():
        if required and path:
            sys.exit(f"Profile not found: {path}. Build one first.")
        return None
    return json.loads(p.read_text(encoding="utf-8"))


# --------------------------------------------------------------------------
# Rewrite
# --------------------------------------------------------------------------

def protect_code(text):
    blocks = []

    def keep(m):
        blocks.append(m.group(0))
        return f"[[CODE_{len(blocks) - 1}]]"

    return FENCE_RE.sub(keep, text), blocks


def restore_code(text, blocks):
    for i, b in enumerate(blocks):
        text = text.replace(f"[[CODE_{i}]]", b)
    return text


def chunk_document(text, target):
    """Split on paragraph boundaries; prefer to break before headings."""
    masked, blocks = protect_code(text)
    paras = re.split(r"\n\s*\n", masked.strip())
    chunks, cur, n = [], [], 0
    for p in paras:
        pw = len(words(p))
        is_heading = p.lstrip().startswith("#")
        if cur and (n + pw > target or (is_heading and n > target * 0.5)):
            chunks.append("\n\n".join(cur))
            cur, n = [], 0
        cur.append(p)
        n += pw
    if cur:
        chunks.append("\n\n".join(cur))
    return [restore_code(c, blocks) for c in chunks]


def numbers_in(text):
    return set(x.rstrip(".,") for x in re.findall(r"\d[\d,.]*%?", prose_only(text)))


def diagnose(text, profile, rhythm=True):
    """List concrete problems a revision pass should fix.
    rhythm=False skips the sentence-length checks, which can only be fixed by restructuring."""
    allow = set(profile.get("allowed_tells", [])) if profile else set()
    base = profile["metrics"] if profile else {}
    m = metrics(text)
    issues = []

    tells = find_tells(prose_only(text), allow)
    if tells:
        issues.append("Remove or replace these stock AI phrases/words: "
                      + ", ".join(f"'{k}' (x{v})" for k, v in tells.items()))

    em_base = base.get("em_dash_per_1k", 1.0)
    if m["em_dash_per_1k"] > max(em_base * 1.5, em_base + 1.5):
        issues.append(f"Too many em dashes ({m['em_dash_per_1k']}/1k words; writer uses "
                      f"{em_base}/1k). Use commas, full stops, or parentheses instead.")

    cv_base = base.get("sent_len_cv", 0.55)
    if rhythm and m["sentences"] >= 6 and m["sent_len_cv"] < min(cv_base * 0.8, 0.45):
        issues.append(f"Sentence lengths are too uniform (variation {m['sent_len_cv']} vs "
                      f"writer's {cv_base}). Mix in short punchy sentences and a few longer ones.")

    mean_base = base.get("sent_len_mean")
    if rhythm and mean_base and m["sentences"] >= 6 and abs(m["sent_len_mean"] - mean_base) > max(5, mean_base * 0.3):
        issues.append(f"Average sentence length is {m['sent_len_mean']} words; the writer "
                      f"averages {mean_base}. Adjust.")

    tri_base = base.get("triads_per_1k", 2.0)
    if m["triads_per_1k"] > max(tri_base * 2, tri_base + 3):
        issues.append("Too many lists of three ('X, Y, and Z'). Break the pattern; use two items, "
                      "or four, or just one strong one.")

    tr_base = base.get("transition_para_pct", 10)
    if m["transition_para_pct"] > tr_base + 20:
        issues.append("Too many paragraphs open with a formal transition word (However, Moreover, "
                      "Additionally...). Start paragraphs the way the writer does.")
    return issues, m


DEPTH_RULES = {
    "light": (
        "Rewriting depth: LIGHT. Make the smallest changes that do the job. Fix real errors, remove "
        "the machine-writing habits listed below, and rephrase only sentences that sound unnatural "
        "or unlike the writer. Leave every sentence that already reads well exactly as it is. "
        "Do not reword for the sake of it, and keep the sentence and paragraph structure."
    ),
    "medium": (
        "Rewriting depth: MEDIUM. Reword most sentences so they sound like the writer, making the "
        "same points in the same order, paragraph by paragraph. Sentences that already sound "
        "exactly like the writer may stay."
    ),
    "strong": (
        "Rewriting depth: STRONG. Rewrite each paragraph afresh, as the writer would have written it "
        "from the same notes: change the wording throughout and restructure sentences freely, "
        "merging or splitting them within the paragraph. Still keep every fact, and keep quotations "
        "word for word. Keep headings exactly as they are (fix only real errors in them) and keep "
        "the sections in the same order; each paragraph's content stays in its section."
    ),
}


def build_system(profile, strength=STRENGTH):
    headings = ("headings stay as they are, apart from real errors" if strength != "medium"
                else "headings (reword lightly at most)")
    parts = [
        "You rewrite drafts so they read as if one specific person wrote them by hand. "
        "You are an editor, not an author: you change how things are said, never what is said.",
        "",
        DEPTH_RULES[strength],
        "",
        "Hard rules:",
        "- Keep every claim, argument, fact, name, number, date, quote and citation. "
        "Add no new facts, examples, statistics or opinions.",
        f"- The result must be correct, clear {ENGLISH}. Fix every grammar, spelling, punctuation "
        "and expression error in the draft. Imitate the writer's voice, never their mistakes: if "
        "the style guide lists recurring errors, avoid them.",
        ERROR_POLICY,
        f"- Keep markdown structure: {headings}, lists stay lists, "
        "**bold** and *italic* markers stay on the same ideas.",
        "- Leave any [[CODE_n]] placeholder exactly as it is.",
        "- Length should be within about 15% of the original chunk.",
        "- Avoid machine-writing habits: stock words like delve, tapestry, crucial, pivotal, "
        "landscape, robust, seamless, foster, leverage; 'it's not X, it's Y' constructions; "
        "constant lists of three; every sentence the same length; paragraphs that open with "
        "Moreover/Furthermore/Additionally; tidy moral-of-the-story endings; heavy em dash use; "
        "over-hedging; announcing what you're about to say.",
        "- Output only the rewritten text. No preamble, no notes.",
    ]
    if profile:
        parts += [
            "",
            "Imitate this writer. Their style guide:",
            "<style_guide>",
            profile["style_guide"],
            "</style_guide>",
            "",
            "Real paragraphs by this writer (proofread). Match their rhythm, vocabulary and "
            "punctuation (do not copy their content):",
            "<examples>",
            "\n\n---\n\n".join(profile["exemplars"]),
            "</examples>",
            "",
            f"Their measured habits: average sentence {profile['metrics']['sent_len_mean']} words "
            f"(variation {profile['metrics']['sent_len_cv']}), "
            f"{profile['metrics']['short_sent_pct']}% short sentences, "
            f"average paragraph {profile['metrics']['para_len_mean']} words, "
            f"em dashes {profile['metrics']['em_dash_per_1k']} per 1,000 words, "
            f"semicolons {profile['metrics']['semicolon_per_1k']} per 1,000 words.",
        ]
        if profile.get("allowed_tells"):
            parts.append("Words this writer genuinely uses, so they are fine: "
                         + ", ".join(profile["allowed_tells"]) + ".")
    else:
        parts += ["", "No profile was given: write in a natural, plain, confident human voice "
                  "with varied rhythm."]
    return "\n".join(parts)


def rewrite_text(src, profile, chunk_words=700, passes=2, proofread=True, strength=STRENGTH):
    """Rewrite the document. Returns (text, percentage of the wording that changed)."""
    chunks = chunk_document(src, chunk_words)
    system = build_system(profile, strength)
    headings = [l.strip() for l in src.splitlines() if l.lstrip().startswith("#")]
    outline = "\n".join(headings) if headings else "(no headings)"
    print(f"Rewriting {len(words(src)):,} words in {len(chunks)} chunk(s) with {MODEL} "
          f"({strength} rewrite)...")

    out_chunks = []
    kept, total = 0, 0  # for the percentage of wording changed, summed chunk by chunk
    for i, chunk in enumerate(chunks, 1):
        masked, blocks = protect_code(chunk)
        if not words(re.sub(r"\[\[CODE_\d+\]\]", "", masked)):
            out_chunks.append(chunk)  # code-only chunk: pass through
            continue
        prev = out_chunks[-1] if out_chunks else ""
        prev_tail = " ".join(prev.split()[-180:]) if prev else "(this is the opening of the piece)"
        user = (
            f"Document outline, for context:\n{outline}\n\n"
            f"End of the previous (already rewritten) section, so you can continue smoothly "
            f"without repeating it:\n<previous>\n{prev_tail}\n</previous>\n\n"
            f"Rewrite this chunk ({i} of {len(chunks)}):\n<chunk>\n{masked}\n</chunk>"
        )
        draft = llm(system, user)

        for _ in range(passes):
            # a light rewrite isn't pushed into restructuring sentences to change their rhythm
            issues, _m = diagnose(restore_code(draft, blocks), profile, rhythm=strength != "light")
            if not issues:
                break
            print(f"  chunk {i}: revising ({len(issues)} issue(s))")
            draft = llm(
                system,
                "Here is a rewritten chunk and the original it came from. Revise the rewrite to "
                "fix the listed problems while keeping the meaning, the writer's voice and the "
                f"{strength} rewriting depth. Output only the revised text.\n\n"
                "Problems:\n- " + "\n- ".join(issues) +
                f"\n\n<original>\n{masked}\n</original>\n\n<rewrite>\n{draft}\n</rewrite>",
            )

        for j in range(len(blocks)):
            if f"[[CODE_{j}]]" not in draft:
                print(f"  ! chunk {i}: model dropped code block {j}; re-attached at the end")
                draft += f"\n\n[[CODE_{j}]]"
        draft = re.sub(r"\[\[CODE_(\d+)\]\]",
                       lambda m: m.group(0) if int(m.group(1)) < len(blocks) else "", draft)
        result = restore_code(draft, blocks)

        if proofread:  # final grammar and expression check, after all style revisions
            checked = proofread_text(result)
            n = count_edits(result, checked)
            if n:
                print(f"  chunk {i}: proofread, {n} correction(s)")
            result = checked
        lost = numbers_in(chunk) - numbers_in(result)
        if lost:
            print(f"  ! chunk {i}: these numbers from the original are missing, check them: "
                  f"{', '.join(sorted(lost))}")
        out_chunks.append(result)
        k, t = wording_overlap(chunk, result)
        kept, total = kept + k, total + t
        print(f"  chunk {i}/{len(chunks)} done")
    changed = round(100 * (1 - 2 * kept / total)) if total else 0
    return "\n\n".join(out_chunks).strip() + "\n", changed


def _save_unlocked(path, write):
    """Write to path; if it's locked (e.g. open in Word), save as 'name (2)', 'name (3)'... instead."""
    for n in range(1, 100):
        p = path if n == 1 else path.with_name(f"{path.stem} ({n}){path.suffix}")
        try:
            write(p)
        except PermissionError:
            if n == 1:
                print(f"\n  ! {path.name} is open in another program (close it in Word to "
                      "overwrite it next time); saving under a new name instead")
            continue
        return p
    sys.exit(f"Couldn't save {path.name}: every file name tried is locked.")


def save_outputs(text, input_path, out, fmt, suffix):
    if out:
        base = Path(out).with_suffix("")
    else:
        OUTPUT_DIR.mkdir(exist_ok=True)
        base = OUTPUT_DIR / f"{input_path.stem}_{suffix}"
    base.parent.mkdir(parents=True, exist_ok=True)
    saved = []
    if fmt in ("docx", "both"):
        saved.append(_save_unlocked(base.with_suffix(".docx"),
                                    lambda p: write_docx(text, p, title=input_path.stem)))
    if fmt in ("md", "both"):
        saved.append(_save_unlocked(base.with_suffix(".md"),
                                    lambda p: p.write_text(text, encoding="utf-8")))
    print()
    for p in saved:
        print(f"Saved: {p}")
    return saved


def proofread_file(input_path, out=None, fmt="docx", chunk_words=700):
    """Correct grammar and expression only, keeping the writer's own wording."""
    input_path = Path(input_path)
    print(f"Reading {input_path.name}...")
    src = read_document(input_path)
    if not words(src):
        sys.exit(f"No text found in {input_path.name}.")
    chunks = chunk_document(src, chunk_words)
    print(f"Proofreading {len(words(src)):,} words in {len(chunks)} chunk(s) ({ENGLISH})...")
    out_chunks, total = [], 0
    for i, chunk in enumerate(chunks, 1):
        fixed = proofread_text(chunk)
        n = count_edits(chunk, fixed)
        total += n
        lost = numbers_in(chunk) - numbers_in(fixed)
        if lost:
            print(f"  ! chunk {i}: these numbers are missing, check them: {', '.join(sorted(lost))}")
        out_chunks.append(fixed)
        print(f"  chunk {i}/{len(chunks)}: {n} correction(s)")
    result = "\n\n".join(out_chunks).strip() + "\n"
    if uses_curly_quotes(src):
        result = curl_quotes(result)
    saved = save_outputs(result, input_path, out, fmt, "corrected")
    print(f"\n{total} correction(s) in total. Your wording and voice are otherwise unchanged.")
    return saved


def humanize_file(input_path, profile, out=None, fmt="docx", chunk_words=700, passes=2,
                  proofread=True, strength=STRENGTH):
    """Read any supported file, rewrite it, save .docx and/or .md. Returns saved paths."""
    input_path = Path(input_path)
    if not profile:
        print("No voice profile yet: using a generic natural voice. "
              "For best results build a profile from your own writing first.")
    print(f"Reading {input_path.name}...")
    src = read_document(input_path)
    if not words(src):
        sys.exit(f"No text found in {input_path.name}.")
    result, changed = rewrite_text(src, profile, chunk_words, passes, proofread, strength)
    if uses_curly_quotes(src):  # match the original's typography
        result = curl_quotes(result)
    saved = save_outputs(result, input_path, out, fmt, "humanized")
    print()
    report(src, result, profile)
    print(f"\nRoughly {changed}% of the wording changed ({strength} rewrite).")
    return saved


# --------------------------------------------------------------------------
# Check / report
# --------------------------------------------------------------------------

ROWS = [
    ("words", "Words"),
    ("sent_len_mean", "Avg sentence length"),
    ("sent_len_cv", "Sentence length variation"),
    ("short_sent_pct", "Short sentences %"),
    ("long_sent_pct", "Long sentences %"),
    ("para_len_mean", "Avg paragraph length"),
    ("vocab_mattr", "Vocabulary range"),
    ("em_dash_per_1k", "Em dashes /1k"),
    ("semicolon_per_1k", "Semicolons /1k"),
    ("triads_per_1k", "Lists of three /1k"),
    ("transition_para_pct", "Transition-led paras %"),
    ("tells_per_1k", "AI tells /1k"),
]


def table(cols):
    w = 26
    print(f"{'':{w}}" + "".join(f"{c[0]:>12}" for c in cols))
    for key, label in ROWS:
        print(f"{label:{w}}" + "".join(f"{str(c[1].get(key, '')):>12}" for c in cols))


def report(before, after, profile):
    cols = [("Original", metrics(before)), ("Rewrite", metrics(after))]
    if profile:
        cols.append(("You", profile["metrics"]))
    table(cols)
    issues, _ = diagnose(after, profile)
    print()
    if issues:
        print("Still worth a look:")
        for x in issues:
            print(f"  - {x}")
    else:
        print("No obvious AI tells left. Read it through once yourself anyway.")


def check_file(path, profile):
    text = read_document(path)
    cols = [("Text", metrics(text))]
    if profile:
        cols.append(("You", profile["metrics"]))
    table(cols)
    allow = set(profile.get("allowed_tells", [])) if profile else set()
    tells = find_tells(prose_only(text), allow)
    if tells:
        print("\nAI tells found: " + ", ".join(
            f"{k} x{v}" for k, v in sorted(tells.items(), key=lambda x: -x[1])))
    issues, _ = diagnose(text, profile)
    if issues:
        print("\nIssues:")
        for x in issues:
            print(f"  - {x}")
    else:
        print("\nLooks clean.")


# --------------------------------------------------------------------------
# Guided (interactive) mode
# --------------------------------------------------------------------------

def clean_path(raw):
    """Handle paths pasted or dragged into a terminal (quotes, PowerShell '& ', escaped spaces)."""
    s = raw.strip()
    if s.startswith("& "):
        s = s[2:].strip()
    if len(s) >= 2 and s[0] == s[-1] and s[0] in "\"'":
        s = s[1:-1]
    if os.name != "nt":
        s = s.replace("\\ ", " ")
    return Path(os.path.expanduser(s))


def pick_file(folder, purpose):
    files = list_documents(folder)
    print()
    if files:
        print(f"Files in {folder.name}/:")
        for i, f in enumerate(files, 1):
            print(f"  {i}. {f.name}")
        prompt = f"Pick a number, or drag a file here and press Enter ({purpose}): "
    else:
        print(f"No files in {folder}. Put your documents there, or drag one in now.")
        prompt = f"Drag a file here (or type its path) and press Enter ({purpose}): "
    raw = input(prompt).strip()
    if not raw:
        return None
    if raw.isdigit() and files and 1 <= int(raw) <= len(files):
        return files[int(raw) - 1]
    p = clean_path(raw)
    if not p.is_file():
        print(f"Couldn't find that file: {p}")
        return None
    if p.suffix.lower() not in SUPPORTED:
        print(f"Unsupported type {p.suffix}. Use .docx, .pdf, .txt or .md.")
        return None
    return p


def open_file(path):
    try:
        if os.name == "nt":
            os.startfile(str(path))  # noqa
        elif sys.platform == "darwin":
            os.system(f'open "{path}"')
        else:
            os.system(f'xdg-open "{path}" >/dev/null 2>&1 &')
    except Exception:
        pass


def ask_strength():
    print("\nHow much should it change?")
    for i, s in enumerate(STRENGTHS, 1):
        print(f"  {i}. {s:<7} {STRENGTH_HELP[s]}")
    raw = input(f"Choose 1-3 (Enter = {STRENGTH}): ").strip().lower()
    if not raw:
        return STRENGTH
    if raw.isdigit() and 1 <= int(raw) <= len(STRENGTHS):
        return STRENGTHS[int(raw) - 1]
    if raw in STRENGTHS:
        return raw
    print(f"Didn't recognise that; using {STRENGTH}.")
    return STRENGTH


def interactive():
    for d in (SAMPLES_DIR, DRAFTS_DIR, OUTPUT_DIR):
        d.mkdir(exist_ok=True)
    print("=" * 56)
    print("  humanizer: rewrite your writing in your own voice")
    print("=" * 56)
    while True:
        profile = load_profile(DEFAULT_PROFILE, required=False)
        status = (f"voice profile ready ({profile['metrics']['words']:,} words of samples)"
                  if profile else "no voice profile yet (option 3)")
        print(f"\nStatus: {status}  |  corrections to {ENGLISH}")
        print("  1. Humanize a document  ->  Word (.docx)")
        print("  2. Correct grammar only, keep my wording  ->  Word (.docx)")
        print("  3. Build / rebuild my voice profile from samples/")
        print("  4. Check a document for AI tells (free)")
        print("  5. Open the output folder")
        print("  6. Quit")
        try:
            choice = input("Choose 1-6: ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            return
        try:
            if choice == "1":
                f = pick_file(DRAFTS_DIR, "to humanize")
                if f:
                    saved = humanize_file(f, profile, strength=ask_strength())
                    if input("\nOpen the Word file now? [Y/n]: ").strip().lower() in ("", "y", "yes"):
                        open_file(saved[0])
            elif choice == "2":
                f = pick_file(DRAFTS_DIR, "to correct")
                if f:
                    saved = proofread_file(f)
                    if input("\nOpen the Word file now? [Y/n]: ").strip().lower() in ("", "y", "yes"):
                        open_file(saved[0])
            elif choice == "3":
                docs = list_documents(SAMPLES_DIR)
                if not docs:
                    print(f"\nPut .docx, .pdf, .txt or .md files of your OWN writing in:\n  {SAMPLES_DIR}\n"
                          "then choose 3 again.")
                    open_file(SAMPLES_DIR)
                    continue
                print(f"\nFound {len(docs)} sample file(s) in samples/.")
                build_profile([SAMPLES_DIR], DEFAULT_PROFILE)
            elif choice == "4":
                f = pick_file(DRAFTS_DIR, "to check")
                if f:
                    print()
                    check_file(f, profile)
            elif choice == "5":
                open_file(OUTPUT_DIR)
                print(f"Output folder: {OUTPUT_DIR}")
            elif choice in ("6", "q", "quit", "exit"):
                return
        except KeyboardInterrupt:
            print("\nCancelled.")
        except SystemExit as e:  # show errors without closing the menu
            if e.code not in (0, None):
                print(f"\n{e.code}")


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def main():
    argv = sys.argv[1:]
    if not argv:
        return interactive()
    # `humanizer.py somefile.docx [--strength light]` (also what happens when you drag a file onto run.bat)
    if (argv[0] not in ("profile", "rewrite", "proofread", "check", "-h", "--help")
            and any(Path(a).is_file() for a in argv)):
        q = argparse.ArgumentParser(description="Humanize one or more files.")
        q.add_argument("files", nargs="+")
        q.add_argument("--strength", choices=STRENGTHS, default=STRENGTH)
        qa = q.parse_args(argv)
        profile = load_profile(DEFAULT_PROFILE, required=False)
        for f in qa.files:
            humanize_file(f, profile, strength=qa.strength)
        return

    ap = argparse.ArgumentParser(description="Rewrite long-form writing in your own voice.")
    sub = ap.add_subparsers(dest="cmd", required=True)
    default_profile = str(DEFAULT_PROFILE) if DEFAULT_PROFILE.exists() else None

    p = sub.add_parser("profile", help="build a style profile from your writing samples")
    p.add_argument("samples", nargs="*", default=[str(SAMPLES_DIR)],
                   help="files or folders of your writing (.docx/.pdf/.txt/.md); default samples/")
    p.add_argument("-o", "--out", default=str(DEFAULT_PROFILE))
    p.add_argument("--exemplar-words", type=int, default=2000)

    r = sub.add_parser("rewrite", help="rewrite a draft in your voice")
    r.add_argument("input")
    r.add_argument("-p", "--profile", default=default_profile)
    r.add_argument("-o", "--out", help="output path (extension is set by --format)")
    r.add_argument("--format", choices=("docx", "md", "both"), default="docx")
    r.add_argument("--chunk-words", type=int, default=700)
    r.add_argument("--passes", type=int, default=2, help="max revise passes per chunk (0 = none)")
    r.add_argument("--no-proofread", action="store_true", help="skip the final grammar pass")
    r.add_argument("--strength", choices=STRENGTHS, default=STRENGTH,
                   help="rewriting depth: light, medium or strong "
                        f"(default {STRENGTH}, from HUMANIZER_STRENGTH)")

    g = sub.add_parser("proofread", help="correct grammar and expression only, keep the wording")
    g.add_argument("input")
    g.add_argument("-o", "--out", help="output path (extension is set by --format)")
    g.add_argument("--format", choices=("docx", "md", "both"), default="docx")
    g.add_argument("--chunk-words", type=int, default=700)

    c = sub.add_parser("check", help="score a document for AI tells (no API call)")
    c.add_argument("input")
    c.add_argument("-p", "--profile", default=default_profile)

    args = ap.parse_args(argv)
    if args.cmd == "profile":
        build_profile(args.samples or [str(SAMPLES_DIR)], args.out, args.exemplar_words)
    elif args.cmd == "rewrite":
        humanize_file(args.input, load_profile(args.profile), args.out, args.format,
                      args.chunk_words, args.passes, not args.no_proofread, args.strength)
    elif args.cmd == "proofread":
        proofread_file(args.input, args.out, args.format, args.chunk_words)
    elif args.cmd == "check":
        check_file(args.input, load_profile(args.profile))


if __name__ == "__main__":
    main()
