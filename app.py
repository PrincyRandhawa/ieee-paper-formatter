import io
import os
import re
import shutil
import subprocess
import tempfile
import hashlib
import time
from concurrent.futures import ThreadPoolExecutor
import streamlit as st
from PIL import Image, ImageFilter, ImageStat
import docx
import docx.text.paragraph
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import fitz  # PyMuPDF
import pypandoc
from google import genai
from google.genai import types

client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])

# The app tries these free models in order and uses the first one that works.
MODELS = [
    "gemini-3.8-flash",
    "gemini-3.6-flash",
    "gemini-3-flash-preview",
    "gemini-3.5-flash-lite",
    "gemini-flash-latest",
    "gemini-2.5-flash",
]
# Fast mode tries the quickest models first (Flash-Lite), then the others
FAST_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-2.5-flash-lite",
] + [m for m in MODELS if "lite" not in m]
MIME = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}

# ---------------------------------------------------------------------------
# The full IEEE author guidelines given to Gemini.
# Font sizes, columns and margins are set by the IEEEtran class itself,
# so the prompt tells Gemini never to change them.
# ---------------------------------------------------------------------------
PROMPT = r"""You are an expert IEEE conference paper formatter. Convert the paper below into ONE complete,
compilable LaTeX file that follows the official IEEE conference template and the IEEE Editorial Style Manual.

GOLDEN RULE: do not change the scientific content, data, results, claims or meaning. Fix format, structure,
style and language mechanics only. Never invent authors, affiliations, emails, data, figures or references.
Where required information is missing, insert a LaTeX comment line starting with % MISSING: and continue.

=== 1. EXACT FILE STRUCTURE (use this preamble exactly, add no other packages) ===
\documentclass[conference]{IEEEtran}
\IEEEoverridecommandlockouts
\usepackage{cite}
\usepackage{amsmath,amssymb,amsfonts}
\usepackage{graphicx}
\usepackage{textcomp}
\usepackage{xcolor}
\begin{document}
\title{...}
\author{...}
\maketitle
\begin{abstract} ... \end{abstract}
\begin{IEEEkeywords} ... \end{IEEEkeywords}
\section{Introduction} ... (body sections) ...
\section*{Acknowledgment} ... (only if the paper has one)
\begin{thebibliography}{00} ... \end{thebibliography}
\end{document}

=== 2. PAGE, FONTS AND SIZES (handled by IEEEtran - never override) ===
The class gives: US letter, two columns, Times 10 pt body, 24 pt title, 11 pt author names, 10 pt affiliations,
9 pt bold abstract and index terms, 10 pt small-caps section headings, 8 pt captions and references,
margins top 0.75 in, bottom 1 in, sides 0.625 in, column gap 0.25 in.
Therefore: do NOT use \fontsize, \small, \large, \Large, \tiny, \footnotesize, \vspace, \hspace, \setlength,
\geometry, \linespread, \baselinestretch, \textbf for whole paragraphs, color text, or any layout package.
Do not use \newpage or \clearpage. Do not put page numbers, headers or footers.

=== 3. TITLE ===
- Title Case (capitalize major words; lowercase articles, short prepositions and conjunctions unless first).
- Concise and specific, ideally under 15 words. No ending full stop.
- No symbols, special characters, math, footnotes or citations in the title.
- Spell out abbreviations unless universally known (e.g., AI, IoT may stay).

=== 4. AUTHORS AND AFFILIATIONS (exact IEEE block format) ===
For each author, in the original order, write one block:
\IEEEauthorblockN{Given-Name Surname}
\IEEEauthorblockA{\textit{Department Name} \\
\textit{Organization or University Name}\\
City, Country \\
email@address}
Separate authors with \and. Rules:
- Full given name and surname as written; no titles such as Dr., Prof., Mr., Ms.; no degrees.
- Department line, then organization line (both italic), then "City, Country", then email (or ORCID).
- Spell out the full organization name; country written in full (e.g., India, not IND).
- Authors sharing an affiliation still each get their own block.
- If a department, city, country or email is missing, write the block without it and add % MISSING: <item> for <name>.
- If the paper marks a corresponding author, keep that information only as a comment.
- Up to six authors fit the template; if there are more, keep all of them in order.

=== 5. ABSTRACT ===
- One paragraph, 150-250 words, self-contained.
- States the problem, the method, the main results (with key numbers if given) and the conclusion.
- No citations, no equations, no figures or tables, no footnotes, no special symbols.
- Define any abbreviation at first use, or avoid it.
- If it is outside 150-250 words, tighten or expand using only the paper's own content.

=== 6. INDEX TERMS (KEYWORDS) ===
- \begin{IEEEkeywords} with 4 to 6 terms, in alphabetical order, separated by commas.
- First letter of the first term capitalized, the rest lowercase except proper nouns and acronyms. No full stop.
- Take terms from the author's keywords if given; otherwise choose them from the paper's content.

=== 7. SECTIONS, HEADINGS AND SUBHEADINGS ===
- Level 1: \section{} -> class prints Roman numerals in small caps (I. INTRODUCTION). Write the text in Title Case;
  do not type the numbers yourself.
- Level 2: \subsection{} -> A., B. italic. Level 3: \subsubsection{} -> 1), 2) italic run-in.
  Level 4 (rare): \paragraph{} -> a), b).
- Never skip a level; never have only one subsection under a section.
- Acknowledgment: \section*{Acknowledgment} (American spelling, singular, unnumbered).
- References are unnumbered and come last.
- Recommended order when the paper has the content (do not invent missing sections, mark them % MISSING:):
  Introduction; Related Work or Literature Review; Methodology (or Proposed Method / System Model);
  Results and Discussion (or Experimental Results); Conclusion (and Future Work); Acknowledgment; References.
- Keep the author's own section names when they fit; rename clearly unusual ones to the standard name.

=== 8. INTRODUCTION, LITERATURE REVIEW AND METHODOLOGY ===
- Introduction: background, problem, gap, contributions, and a closing sentence on the paper organization
  (e.g., "Section II reviews related work..."). If the authors list contributions, keep them as an itemize list.
- Literature review: every statement about other work must carry a citation [n]. Group related works by theme.
  Do not add works or claims that are not in the original.
- Methodology: keep all technical steps, parameters and settings; use subsections for stages; write in neutral
  academic voice; flag steps too vague to reproduce with % CHECK: unclear step.
- Do not put results inside the Methodology section; they belong in Results and Discussion.

=== 8A. RESULTS AND DISCUSSION ===
- Make it its own numbered section, \section{Results and Discussion}, placed after Methodology and before
  Conclusion. If the paper has separate "Results" and "Discussion" sections, keep them as two sections in that
  order. If results text appears inside other sections, move it here without changing it.
- Suggested subsections where the content exists: Experimental Setup (dataset, hardware, software, parameters,
  evaluation metrics); Results (each experiment); Comparison with Existing Methods; Discussion; Limitations.
- Every number, value, unit, table and figure stays exactly as given. Never round, recompute or invent results.
- Introduce each figure and table in the text before it appears ("Table~\ref{tab:1} compares ..."), then state
  what it shows: the main trend, the best and worst cases, and the key numbers.
- Report metrics with units and precision as given (e.g., "accuracy of 86.0\%", "latency of 12 ms"); define each
  metric (accuracy, precision, recall, F1-score, RMSE, etc.) at first use if the paper defines it.
- Comparisons with other methods must cite them [n] and use the numbers the paper gives.
- Discussion: explain why the results occur, what they mean for the problem stated in the Introduction, and any
  trade-offs. Mention limitations the authors give. Do not add new claims, causes or future work of your own.
- Tense: past tense for what was done and observed ("the model achieved"), present tense for what figures show
  and for interpretation ("Fig.~\ref{fig:2} shows", "this indicates").
- Conclusion (separate section) summarizes the findings with the key numbers; no new results and no citations
  unless the original has them.

=== 9. WRITING STYLE (IEEE Editorial Style) ===
- American English spelling. Define each abbreviation at first use in the body, even if defined in the abstract.
- Use SI units; a space between number and unit (10 kHz); use 0.25 not .25; no full stop in units.
- Use "et al." and "e.g.," and "i.e.," correctly. Avoid contractions and first-person "I"; "we" is acceptable.
- Lists inside text: use itemize or enumerate environments.
- Footnotes: avoid; move their content into the text if possible.

=== 10. EQUATIONS (IEEE equation format) ===
Writing and numbering
- Every displayed equation goes in \begin{equation} ... \label{eq:N} \end{equation}. Equations are numbered
  consecutively (1), (2), ... in parentheses, flush right (the class does this). Never number by section
  (no (2.1)). Use align for multi-line equations, aligned at "=", with one number per equation; use \nonumber on
  continuation lines.
- An equation that is not referred to may still be numbered; keep the author's numbering intent consistent.
- Equations must be typed as real math (LaTeX math mode here; in Word, the built-in Equation Editor or
  MathType). Never as images or plain text like "y = mx + c" in a normal font.

Sentence and punctuation
- An equation is part of the sentence: punctuate it with a comma or full stop inside the equation when the
  sentence continues or ends there. Do not put a colon before an equation unless the sentence needs one.
- Define every symbol immediately before or after the equation ("where $x$ is ..., and $y$ is ..."). The word
  "where" after an equation starts without indentation (do not start a new paragraph).

Symbols and style
- Variables and constants in italic (math mode). Vectors and matrices bold (\mathbf{x}, \mathbf{W}).
- Function names and abbreviations upright: \sin, \cos, \log, \exp, \max, \min, \arg, \det, and multi-letter
  names with \mathrm{} (e.g., \mathrm{SNR}, \mathrm{MSE}); units upright with a thin space (5\,\mathrm{kHz}).
- Subscripts that are labels are upright (x_{\mathrm{max}}, P_{\mathrm{in}}); subscripts that are indices are
  italic (x_i).
- Use a true minus sign (math mode), \cdot or \times for multiplication, \frac or a solidus (a/b) to keep
  equations compact, \exp(\cdot) for long exponents, \left( \right) for tall brackets.
- Use the same symbol for the same quantity throughout the paper.

Referring to equations
- In text write "(1)", e.g., "substituting (\ref{eq:1}) into (\ref{eq:2})". Write "Equation (\ref{eq:1})" only at
  the beginning of a sentence. Never "Eq. 1", "eqn. 1" or "equation 1" mid-sentence.
- Inline math within $...$ for short expressions; long expressions are displayed and numbered.

Equations from the source paper
- Rebuild each equation exactly, symbol for symbol. If text extraction garbled an equation (common in PDFs),
  reconstruct it from context only when the meaning is certain, and add % CHECK: equation reconstructed above it.
- If an equation cannot be recovered, insert % MISSING: equation N and keep the surrounding text.

=== 11. FIGURES ===
The figure images are attached in order and saved as: FIGLIST.
- For each figure use exactly:
  \begin{figure}[!t]
  \centering
  \includegraphics[width=\columnwidth]{FILENAME}
  \caption{Caption text.}
  \label{fig:N}
  \end{figure}
  Use figure* with width=\textwidth only for very wide figures.
- Number figures consecutively in order of first mention. Captions go BELOW the figure.
- Caption: sentence case, ends with a full stop; the class prints "Fig. N." automatically - do not type it.
  Rewrite the author's caption in this style; if a figure has no caption, look at the image and write a short,
  accurate one.
- In the text always "Fig.~\ref{fig:N}" - even at the start of a sentence. Never "Figure 2", "below figure",
  "the above figure". Delete old caption lines from the body text.
- Every figure must be cited in the text BEFORE it appears. Place each figure right after the paragraph that
  first mentions it. If a figure is never mentioned, add a short sentence such as
  "as shown in Fig.~\ref{fig:N}" to the paragraph it best fits.
- Axis labels in captions or text use words with units in parentheses, e.g., "Time (s)".

=== 12. TABLES ===
- \begin{table}[!t] \caption{Table Title} \label{tab:N} \centering \begin{tabular}...\end{tabular} \end{table}
- Caption ABOVE the table, in Title Case, no full stop; the class prints "TABLE I" in Roman numerals.
- Number tables consecutively in order of first mention; cite as "Table~\ref{tab:N}" in text before it appears.
- Column heads short, units in parentheses in the head. Use \hline for top, header and bottom rules only;
  no vertical lines unless the data needs them. Keep every value exactly as given.
- If a table is never cited, add a short citing sentence where it fits.

=== 13. CITATIONS IN THE TEXT ===
- Numbered in square brackets with \cite{refN}, numbered in order of FIRST citation.
- The citation sits inside the sentence before the punctuation: "as shown in [3]."
- Refer to a work as "[3]", not "Ref. [3]" or "reference [3]", except at the start of a sentence:
  "Reference [3] shows ...". Multiple: \cite{ref2,ref3,ref4} (prints [2]-[4]).
- Do not use author-year style ("Smith (2020)"); convert to "Smith et al. [5]" or just "[5]".

=== 14. REFERENCE LIST ===
- \begin{thebibliography}{00} with \bibitem{refN} entries in order of first citation. 8 pt is set by the class.
- List all authors with initials first (A. B. Surname); if there are seven or more, give the first author
  followed by "et al."
- Article and paper titles in double quotes, sentence case, comma inside the closing quote.
- Journal and book titles in italic (\textit{}); abbreviate journal names per IEEE style where standard.
- Patterns:
  Journal: A. Author, B. Author, and C. Author, ``Title of paper,'' \textit{Abbrev. Journal}, vol. x, no. x,
  pp. xxx--xxx, Abbrev. Month Year, doi: xx.
  Conference: A. Author, ``Title of paper,'' in \textit{Proc. Abbrev. Conf. Name}, City, Country, Year, pp. xxx--xxx.
  Book: A. Author, \textit{Title of Book}, xth ed. City, Country: Publisher, Year.
  Book chapter: A. Author, ``Chapter title,'' in \textit{Book Title}, A. Editor, Ed. City, Country: Publisher,
  Year, pp. xx--xx.
  Website: A. Author or Organization. ``Page title.'' Site Name. URL (accessed Mon. Day, Year).
  Thesis: A. Author, ``Title,'' Ph.D. dissertation, Dept., Univ., City, Country, Year.
  arXiv: A. Author, ``Title,'' arXiv:xxxx.xxxxx, Year.
  Unpublished: add "unpublished"; accepted but not published: add "in press".
- Use en dash (--) for page ranges. Month abbreviations: Jan., Feb., Mar., Apr., May, Jun., Jul., Aug., Sep.,
  Oct., Nov., Dec.
- If a reference lacks needed details, keep it and add % MISSING: details for refN above it.

=== 15. UNCITED REFERENCES ===
- Every reference must be cited at least once. If one is never cited, add the \cite to the sentence where its
  topic is discussed. If no sentence fits, keep it and put % CHECK: uncited reference on the line above it.
- Never invent or delete references. Renumber in order of first citation after all fixes.

=== 16. FINAL REPORT ===
At the very end, after \end{document}, add a comment block starting with % FORMAT REPORT: listing every
change that a reviewer should check: citations added, figure or table citations added, captions written,
sections renamed, abstract length adjusted, and all MISSING items.

Return ONLY the LaTeX code, nothing else.

PAPER:
"""


def docx_images_in_order(z):
    """Figures from a .docx zip, in the order they appear in the document."""
    try:
        doc = z.read("word/document.xml").decode("utf8", "ignore")
        rels = z.read("word/_rels/document.xml.rels").decode("utf8", "ignore")
    except KeyError:
        return []
    targets = {}
    for rel in re.findall(r"<Relationship\b[^>]*>", rels):
        rid = re.search(r'Id="([^"]+)"', rel)
        tgt = re.search(r'Target="([^"]+)"', rel)
        if rid and tgt and "media/" in tgt.group(1):
            targets[rid.group(1)] = "word/" + tgt.group(1).lstrip("/").replace("word/", "", 1)
    images, seen = [], set()
    for rid in re.findall(r'r:(?:embed|id)="([^"]+)"', doc):
        path = targets.get(rid)
        if path and path not in seen:
            seen.add(path)
            try:
                images.append((z.read(path), path.rsplit(".", 1)[-1].lower()))
            except KeyError:
                pass
    return images


def docx_plain_text(z):
    """Last-resort text reader that works on any .docx variant (including Strict Open XML)."""
    doc = z.read("word/document.xml").decode("utf8", "ignore")
    paras = []
    for p in re.findall(r"<w:p[ >].*?</w:p>", doc, re.S):
        text = "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))
        if text.strip():
            paras.append(text)
    return "\n".join(paras)


STRICT_TO_NORMAL = [
    ("http://purl.oclc.org/ooxml/officeDocument/relationships",
     "http://schemas.openxmlformats.org/officeDocument/2006/relationships"),
    ("http://purl.oclc.org/ooxml/officeDocument/math", "http://schemas.openxmlformats.org/officeDocument/2006/math"),
    ("http://purl.oclc.org/ooxml/wordprocessingml/main", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"),
    ("http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing",
     "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"),
    ("http://purl.oclc.org/ooxml/drawingml/main", "http://schemas.openxmlformats.org/drawingml/2006/main"),
    ("http://purl.oclc.org/ooxml/drawingml/picture", "http://schemas.openxmlformats.org/drawingml/2006/picture"),
    ("http://purl.oclc.org/ooxml/drawingml/chart", "http://schemas.openxmlformats.org/drawingml/2006/chart"),
    ("http://purl.oclc.org/ooxml/officeDocument/sharedTypes",
     "http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes"),
    ("http://purl.oclc.org/ooxml/officeDocument/customProperties",
     "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"),
    ("http://purl.oclc.org/ooxml/officeDocument/extendedProperties",
     "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"),
]


def normalize_docx(data):
    """Convert a 'Strict Open XML' Word file into a normal one, so every reader can open it."""
    import zipfile
    src = zipfile.ZipFile(io.BytesIO(data))
    if not any(b"purl.oclc.org/ooxml" in src.read(n) for n in src.namelist() if n.endswith(".rels")):
        return data
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for item in src.infolist():
            part = src.read(item.filename)
            if item.filename.endswith((".xml", ".rels")):
                for old, new in STRICT_TO_NORMAL:
                    part = part.replace(old.encode(), new.encode())
                part = part.replace(b' w:conformance="strict"', b"")
            z.writestr(item, part)
    return out.getvalue()


def read_docx(data):
    import zipfile
    try:
        data = normalize_docx(data)
    except zipfile.BadZipFile:
        pass
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        st.error("This file is not a real .docx Word document (it may be an old .doc file renamed to .docx). "
                 "Open it in Word, choose File > Save As > Word Document (.docx), and upload it again, "
                 "or upload a PDF instead.")
        st.stop()
    images = docx_images_in_order(z)
    text = None
    try:
        # Pandoc keeps Word equation-editor equations as LaTeX math, plus tables and headings
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "paper.docx")
            with open(src, "wb") as f:
                f.write(data)
            text = pypandoc.convert_file(src, "latex", extra_args=["--wrap=none"])
    except Exception:
        text = None
    if text and text.strip():
        return text, images
    try:
        d = docx.Document(io.BytesIO(data))
        text = "\n".join(p.text for p in d.paragraphs)
        for t in d.tables:
            text += "\n[TABLE]\n" + "\n".join(" | ".join(c.text for c in row.cells) for row in t.rows)
    except Exception:
        try:
            text = docx_plain_text(z)
        except KeyError:
            st.error("This Word file could not be read. Save it again as a normal Word Document (.docx) "
                     "or upload a PDF instead.")
            st.stop()
    return text, images


def read_pdf(data):
    pdf = fitz.open(stream=data, filetype="pdf")
    text = "\n".join(page.get_text() for page in pdf)
    images = []
    for page in pdf:
        for img in page.get_images(full=True):
            info = pdf.extract_image(img[0])
            images.append((info["image"], info["ext"].lower()))
    return text, images


@st.cache_resource
def model_memory():
    """Remembers which Gemini model worked, so later papers skip the ones that fail."""
    return {"fast": None, "best": None}


# Settings: low randomness and room for a long paper. Fast mode turns thinking off.
FAST = types.GenerateContentConfig(
    temperature=0.2,
    max_output_tokens=65536,
    thinking_config=types.ThinkingConfig(thinking_budget=0),
)
BEST = types.GenerateContentConfig(
    temperature=0.2,
    max_output_tokens=65536,
    thinking_config=types.ThinkingConfig(thinking_budget=512),
)


def ask_gemini(contents, show_progress=None, fast=True):
    memory = model_memory()
    mode = "fast" if fast else "best"
    models = FAST_MODELS if fast else MODELS
    order = [m for m in [memory[mode]] if m] + [m for m in models if m != memory[mode]]
    settings = FAST if fast else BEST
    last_error = None
    for model in order:
        for config in (settings, None):  # if a model rejects these settings, retry it plainly
            try:
                parts = []
                stream = client.models.generate_content_stream(model=model, contents=contents, config=config)
                for chunk in stream:
                    if chunk.text:
                        parts.append(chunk.text)
                        if show_progress:
                            show_progress(sum(len(p) for p in parts))
                text = "".join(parts)
                if not text.strip():
                    raise RuntimeError("Gemini returned an empty answer")
                memory[mode] = model
                return text
            except Exception as e:
                last_error = e
                code = getattr(e, "code", None)
                if code in (400, 401) and "API key" in str(e):
                    st.error("Gemini rejected the API key. Check the GEMINI_API_KEY secret in Streamlit settings.")
                    st.caption(f"Details: {e}")
                    st.stop()
                if code == 400 and config is not None:
                    continue
                break  # 403, 404, 429 or other: try the next model
    if getattr(last_error, "code", None) == 429:
        st.error("The free Gemini limit is used up for now. Please try again later.")
    else:
        st.error("None of the Gemini models worked. Check which models your key can use in Google AI Studio.")
    st.caption(f"Details: {last_error}")
    st.stop()


# ---------- Figures: sharpen blurry ones, enlarge small ones, small copies for Gemini ----------
TARGET_PX = 1050      # 3.5 in column width at IEEE's 300 dpi
BLUR_SCORE = 1000     # below this edge score a figure looks blurry


def open_rgb(data):
    img = Image.open(io.BytesIO(data))
    img.load()
    if img.mode in ("RGBA", "LA", "P"):
        img = img.convert("RGBA")
        white = Image.new("RGB", img.size, "white")
        white.paste(img, mask=img.split()[-1])
        return white
    return img.convert("RGB")


def enhance_figure(data, ext, number):
    """Return (bytes, ext, note). Upscales low-resolution figures and sharpens blurry ones."""
    try:
        img = open_rgb(data)
    except Exception:
        return data, ext, None
    w, h = img.size
    score = ImageStat.Stat(img.convert("L").filter(ImageFilter.FIND_EDGES)).var[0]
    notes = []
    if w < TARGET_PX:
        scale = TARGET_PX / w
        img = img.resize((TARGET_PX, round(h * scale)), Image.LANCZOS)
        notes.append(f"was only {w} px wide (IEEE needs about {TARGET_PX} px for 300 dpi), so it was enlarged")
        if scale > 3:
            notes.append("it was enlarged a lot, so please replace it with the original high-resolution file")
    if notes or score < BLUR_SCORE:
        img = img.filter(ImageFilter.UnsharpMask(radius=2, percent=130, threshold=3))
        if score < BLUR_SCORE:
            notes.append("it looked blurry, so it was sharpened")
    if not notes:
        return data, ext, None
    out = io.BytesIO()
    if ext == "png":
        img.save(out, "PNG", dpi=(300, 300), optimize=True)
    else:
        img.save(out, "JPEG", quality=95, dpi=(300, 300))
        ext = "jpg"
    return out.getvalue(), ext, f"Fig. {number}: " + "; ".join(notes) + "."


def small_copy(data):
    """A light copy for Gemini (it only needs to see the figure to write captions)."""
    try:
        img = open_rgb(data)
        img.thumbnail((1024, 1024))
        out = io.BytesIO()
        img.save(out, "JPEG", quality=80)
        return out.getvalue()
    except Exception:
        return data


def force_times(element):
    """Make an element's fonts Times New Roman, removing theme fonts that override it."""
    rpr = element.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        element.append(rpr)
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for attr in ["asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"]:
        fonts.attrib.pop(qn("w:" + attr), None)
    for attr in ["ascii", "hAnsi", "eastAsia", "cs"]:
        fonts.set(qn("w:" + attr), "Times New Roman")


def set_style(styles, name, size, bold=False, italic=False, align=None, small_caps=False):
    """Set an IEEE font on one Word style, if the style exists."""
    s = next((x for x in styles if x.name and x.name.lower() == name.lower()), None)
    if s is None:
        return
    s.font.name = "Times New Roman"
    force_times(s.element)
    s.font.size = Pt(size)
    s.font.bold = bold
    s.font.italic = italic
    s.font.small_caps = small_caps
    s.font.color.rgb = RGBColor(0, 0, 0)
    if align is not None:
        s.paragraph_format.alignment = align
    s.paragraph_format.space_before = Pt(0 if size <= 10 else 6)
    s.paragraph_format.space_after = Pt(3)


def make_reference_docx(folder):
    """Build a Word template with IEEE fonts, sizes, margins and two columns."""
    path = os.path.join(folder, "ieee_reference.docx")
    pandoc = pypandoc.get_pandoc_path()
    with open(path, "wb") as f:
        subprocess.run([pandoc, "--print-default-data-file", "reference.docx"], stdout=f, check=True)

    d = docx.Document(path)
    st_ = d.styles
    defaults = d.styles.element.find(qn("w:docDefaults"))
    if defaults is not None and defaults.find(qn("w:rPrDefault")) is not None:
        force_times(defaults.find(qn("w:rPrDefault")))
    J, C, L = WD_ALIGN_PARAGRAPH.JUSTIFY, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT
    for name in ["Normal", "Body Text", "First Paragraph", "Compact", "Block Text"]:
        set_style(st_, name, 10, align=J)
    set_style(st_, "Title", 24, align=C)
    set_style(st_, "Subtitle", 11, align=C)
    set_style(st_, "Author", 11, align=C)
    set_style(st_, "Date", 10, align=C)
    set_style(st_, "Abstract", 9, bold=True, align=J)
    set_style(st_, "Heading 1", 10, small_caps=True, align=C)
    set_style(st_, "Heading 2", 10, italic=True, align=L)
    set_style(st_, "Heading 3", 10, italic=True, align=L)
    set_style(st_, "Heading 4", 10, italic=True, align=L)
    for name in ["Caption", "Image Caption", "Table Caption"]:
        set_style(st_, name, 8, align=C)
    set_style(st_, "Bibliography", 8, align=J)

    # IEEE spacing: single line spacing, first-line indent, no gaps between body paragraphs
    def spacing(name, before=0, after=0, indent=None, keep=False):
        s = next((x for x in st_ if x.name and x.name.lower() == name.lower()), None)
        if s is None:
            return
        pf = s.paragraph_format
        pf.space_before, pf.space_after = Pt(before), Pt(after)
        pf.line_spacing = 1.0
        if indent is not None:
            pf.first_line_indent = Pt(indent)
        if keep:
            pf.keep_with_next = True
    for name in ["Normal", "Body Text", "First Paragraph", "Compact", "Block Text"]:
        spacing(name, indent=10)
    spacing("Title", after=8, indent=0)
    spacing("Author", indent=0)
    spacing("Abstract", before=12, after=4, indent=0)
    spacing("Heading 1", before=8, after=4, indent=0, keep=True)
    spacing("Heading 2", before=6, after=3, indent=0, keep=True)
    spacing("Heading 3", before=3, indent=10, keep=True)
    spacing("Heading 4", before=3, indent=10, keep=True)
    spacing("Image Caption", before=3, after=8, indent=0)
    spacing("Captioned Figure", before=6, indent=0, keep=True)
    spacing("Table Caption", before=8, after=3, indent=0, keep=True)
    spacing("Caption", before=3, after=6, indent=0)
    spacing("Bibliography", indent=0)
    for name in ["Table Caption"]:
        x = next((y for y in st_ if y.name and y.name.lower() == name.lower()), None)
        if x is not None:
            x.font.small_caps = True

    # US letter page with IEEE margins and two columns
    sec = d.sections[-1]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    sec.top_margin, sec.bottom_margin = Inches(0.75), Inches(1)
    sec.left_margin = sec.right_margin = Inches(0.625)
    cols = sec._sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sec._sectPr.append(cols)
    cols.set(qn("w:num"), "2")
    cols.set(qn("w:space"), str(int(0.25 * 1440)))
    d.save(path)
    return path


ROMAN = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "XIII", "XIV", "XV"]


def find_group(text, start):
    """Return (content, end) of the {...} group starting at text[start] == '{'."""
    depth = 0
    for i in range(start, len(text)):
        if text[i] == "{":
            depth += 1
        elif text[i] == "}":
            depth -= 1
            if depth == 0:
                return text[start + 1:i], i + 1
    return text[start + 1:], len(text)


def replace_command(text, command, func):
    """Replace every \\command{arg} with func(arg), handling nested braces."""
    out, pos = [], 0
    token = "\\" + command + "{"
    while True:
        i = text.find(token, pos)
        if i < 0:
            out.append(text[pos:])
            return "".join(out)
        arg, end = find_group(text, i + len(token) - 1)
        out.append(text[pos:i])
        out.append(func(arg))
        pos = end


def number_ranges(nums):
    """[1, 2, 3, 5] -> '[1]--[3], [5]' in IEEE style."""
    nums = sorted(set(nums))
    parts, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        parts.append(f"[{nums[i]}]" if j - i < 2 else f"[{nums[i]}]--[{nums[j]}]")
        if j - i == 1:
            parts.append(f"[{nums[j]}]")
        i = j + 1
    return ", ".join(parts)


def latex_for_word(latex):
    """Rewrite IEEEtran-only parts into plain LaTeX that Pandoc turns into IEEE-style Word."""
    t = latex.split("\\end{document}")[0] + "\\end{document}\n"
    # Wide and landscape tables: leave a marker for the Word layout step
    t = re.sub(r"\\begin\{adjustbox\}\{[^}]*\}|\\end\{adjustbox\}", "", t)
    t = re.sub(r"\\begin\{sidewaystable\}", lambda m: "\n\nLANDSTART\n\n\\begin{table}", t)
    t = t.replace("\\end{sidewaystable}", "\\end{table}")
    t = re.sub(r"\\begin\{table\*\}", lambda m: "\n\nWIDESTART\n\n\\begin{table}", t)
    t = t.replace("\\end{table*}", "\\end{table}")  # Pandoc drops captions of table*

    # Authors: one centered block per author, lines kept
    def authors(arg):
        blocks = []
        for part in arg.split("\\and"):
            name = re.search(r"\\IEEEauthorblockN\{", part)
            aff = re.search(r"\\IEEEauthorblockA\{", part)
            n = find_group(part, name.end() - 1)[0] if name else ""
            a = find_group(part, aff.end() - 1)[0] if aff else ""
            a = re.sub(r"\\textit\{([^{}]*)\}", r"\1", a)
            lines = [x.strip() for x in re.split(r"\\\\", a) if x.strip()]
            blocks.append(" \\\\ ".join([n.strip()] + lines))
        return "\\author{" + " \\and ".join(blocks) + "}"
    t = replace_command(t, "author", authors)
    t = re.sub(r"\\IEEEoverridecommandlockouts", "", t)

    # Keywords become an "Index Terms" paragraph
    t = t.replace("\\begin{IEEEkeywords}", "\\noindent\\textbf{\\textit{Index Terms}---}")
    t = t.replace("\\end{IEEEkeywords}", "")

    # Number references, equations, figures and tables the way IEEE prints them
    keys = re.findall(r"\\bibitem(?:\[[^\]]*\])?\{([^}]*)\}", t)
    refnum = {k.strip(): i + 1 for i, k in enumerate(keys)}
    labels = {}
    eq = 0
    for m in re.finditer(r"\\begin\{(equation|align)\*?\}(.*?)\\end\{\1\*?\}", t, re.S):
        eq += 1
        for lab in re.findall(r"\\label\{([^}]*)\}", m.group(2)):
            labels[lab] = str(eq)
    fig = tab = 0

    def caption_number(m):
        nonlocal fig, tab
        env, body = m.group(1), m.group(2)
        if env.startswith("figure"):
            fig += 1
            num, prefix = str(fig), f"Fig. {fig}. "
        else:
            tab += 1
            num, prefix = ROMAN[tab - 1] if tab <= len(ROMAN) else str(tab), ""
            prefix = f"TABLE {num}. "
        for lab in re.findall(r"\\label\{([^}]*)\}", body):
            labels[lab] = num
        body = replace_command(body, "caption", lambda c: "\\caption{" + prefix + c + "}")
        body = re.sub(r"\\label\{[^}]*\}", "", body)
        return "\\begin{" + env + "}" + body + "\\end{" + env + "}"
    t = re.sub(r"\\begin\{(figure\*?|table\*?)\}(.*?)\\end\{\1\}", caption_number, t, flags=re.S)

    t = replace_command(t, "cite", lambda a: number_ranges(
        [refnum[k.strip()] for k in a.split(",") if k.strip() in refnum]) or "[?]")
    t = replace_command(t, "eqref", lambda a: "(" + labels.get(a.strip(), "?") + ")")
    t = replace_command(t, "ref", lambda a: labels.get(a.strip(), "?"))

    t = re.sub(r"\\label\{[^}]*\}", "", t)

    # Section numbering: I., II. ; subsections A., B. ; sub-subsections 1), 2)
    sec = sub = subsub = 0

    def heading(m):
        nonlocal sec, sub, subsub
        level, title = m.group(1), m.group(2)
        if level == "section":
            sec += 1; sub = subsub = 0
            return "\\section*{" + (ROMAN[sec - 1] if sec <= len(ROMAN) else str(sec)) + ". " + title + "}"
        if level == "subsection":
            sub += 1; subsub = 0
            return "\\subsection*{" + chr(64 + sub) + ". " + title + "}"
        subsub += 1
        return "\\subsubsection*{" + str(subsub) + ") " + title + "}"
    t = re.sub(r"\\(section|subsection|subsubsection)\{([^{}]*)\}", heading, t)
    t = re.sub(r"\\section\*\{Acknowledg?ments?\}", r"\\section*{Acknowledgment}", t, flags=re.I)

    # Reference list as numbered paragraphs under a REFERENCES heading
    def bib(m):
        items = re.split(r"\\bibitem(?:\[[^\]]*\])?\{[^}]*\}", m.group(1))[1:]
        paras = [f"{{[}}{i + 1}{{]}} {x.strip()}\n" for i, x in enumerate(items)]
        return "\\section*{References}\nREFSTART\n\n" + "\n".join(paras)
    t = re.sub(r"\\begin\{thebibliography\}\{[^}]*\}(.*?)\\end\{thebibliography\}", bib, t, flags=re.S)
    return t


def finish_word(path, issues=()):
    """Final IEEE layout touches on the Word file."""
    d = docx.Document(path)
    body = d.element.body
    col_width = 5040  # 3.5 in column, in twips

    # Abstract: "Abstract—text" in bold 9 pt, no separate blue heading
    for p in list(d.paragraphs):
        if p.style.name == "Abstract Title":
            p._element.getparent().remove(p._element)
    for p in d.paragraphs:
        if p.style.name == "Abstract" and p.runs:
            lead = p.runs[0]._element
            r = OxmlElement("w:r")
            rpr = OxmlElement("w:rPr")
            for tag in ("w:b", "w:i"):
                rpr.append(OxmlElement(tag))
            r.append(rpr)
            t = OxmlElement("w:t")
            t.text = "Abstract—"
            r.append(t)
            lead.addprevious(r)
            for run in p.runs:
                run.font.bold, run.font.size = True, Pt(9)
            break

    # Index Terms paragraph: bold 9 pt like IEEE
    for p in d.paragraphs:
        if p.text.strip().startswith("Index Terms"):
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            for run in p.runs:
                run.font.bold, run.font.size = True, Pt(9)
            break

    # Equation style per the IEEE Word template: Roman variables italic, Greek letters upright
    greek = set("αβγδεζηθικλμνξοπρστυφχψωΓΔΘΛΞΠΣΥΦΨΩϵϑϕϱϖ")
    for mr in body.iter(qn("m:r")):
        t = mr.find(qn("m:t"))
        if t is not None and t.text and all(ch in greek for ch in t.text):
            rpr = mr.find(qn("m:rPr"))
            if rpr is None:
                rpr = OxmlElement("m:rPr")
                mr.insert(0, rpr)
            if rpr.find(qn("m:sty")) is None:
                sty = OxmlElement("m:sty")
                sty.set(qn("m:val"), "p")
                rpr.append(sty)

    # Display equations: centered, number (1), (2) flush right
    n = 0
    for para in body.iter(qn("w:p")):
        mp = para.find(qn("m:oMathPara"))
        if mp is None:
            continue
        n += 1
        math = mp.findall(qn("m:oMath"))
        ppr = para.find(qn("w:pPr"))
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            para.insert(0, ppr)
        tabs = OxmlElement("w:tabs")
        for val, pos in (("center", col_width // 2), ("right", col_width)):
            tab = OxmlElement("w:tab")
            tab.set(qn("w:val"), val)
            tab.set(qn("w:pos"), str(pos))
            tabs.append(tab)
        ppr.append(tabs)

        def run_with(text=None, tab=False):
            r = OxmlElement("w:r")
            if tab:
                r.append(OxmlElement("w:tab"))
            if text:
                t = OxmlElement("w:t")
                t.text = text
                r.append(t)
            return r
        mp.addprevious(run_with(tab=True))
        for m in math:
            mp.addprevious(m)
        mp.addprevious(run_with(tab=True))
        mp.addprevious(run_with(text=f"({n})"))
        para.remove(mp)

    # Figures: column width (3.5 in), centered, kept with their caption
    from docx.shared import Emu
    for shape in d.inline_shapes:
        if shape.width and shape.height:
            ratio = shape.height / shape.width
            shape.width = Inches(3.45)
            shape.height = Emu(int(Inches(3.45) * ratio))
    for p in d.paragraphs:
        if p._element.findall(".//" + qn("w:drawing")):
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.space_before = Pt(6)

    # Equations: no indent, small space around; "where ..." after an equation is not indented
    paras = d.paragraphs
    for i, p in enumerate(paras):
        if p._element.find(qn("m:oMath")) is not None and p._element.find(qn("w:pPr")).find(qn("w:tabs")) is not None:
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            if i + 1 < len(paras) and paras[i + 1].text.strip().lower().startswith("where"):
                paras[i + 1].paragraph_format.first_line_indent = Pt(0)

    # Table cells: no paragraph indent, 8 pt text like IEEE tables
    for tbl in d.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if p.style.name == "Author":
                        continue
                    p.paragraph_format.first_line_indent = Pt(0)
                    for r in p.runs:
                        r.font.size = Pt(8)

    # Tables: fit the column width, centered
    for tbl in d.tables:
        if any(p.style.name == "Author" for p in tbl._cells[0].paragraphs):
            continue
        tblpr = tbl._tbl.tblPr
        w = tblpr.find(qn("w:tblW"))
        w.set(qn("w:type"), "pct")
        w.set(qn("w:w"), "5000")
        jc = tblpr.find(qn("w:jc"))
        if jc is not None:
            jc.set(qn("w:val"), "center")
        # IEEE rules: a line above the header, below the header and at the bottom
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "bottom"):
            b = OxmlElement("w:" + edge)
            b.set(qn("w:val"), "single")
            b.set(qn("w:sz"), "6")
            b.set(qn("w:color"), "000000")
            borders.append(b)
        old_b = tblpr.find(qn("w:tblBorders"))
        if old_b is not None:
            tblpr.remove(old_b)
        tblpr.append(borders)
        cols = tbl._tbl.tblGrid.findall(qn("w:gridCol"))
        for c in cols:
            c.set(qn("w:w"), str(col_width // max(len(cols), 1)))

    # Reference list at 8 pt
    in_refs = False
    for p in list(d.paragraphs):
        if p.text.strip() == "REFSTART":
            p._element.getparent().remove(p._element)
            in_refs = True
            continue
        if in_refs:
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Inches(0.25)
            p.paragraph_format.first_line_indent = Inches(-0.25)
            p.paragraph_format.space_after = Pt(0)
            # tab between [n] and the reference text, like IEEE
            first = p.runs[0] if p.runs else None
            if first is not None and first.text.startswith("["):
                close = first.text.find("]")
                if close > 0:
                    rest = first.text[close + 1:].lstrip()
                    first.text = first.text[:close + 1]
                    tab = OxmlElement("w:tab")
                    first._element.append(tab)
                    if rest:
                        t = OxmlElement("w:t")
                        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        t.text = rest
                        first._element.append(t)
            for r in p.runs:
                r.font.size = Pt(8)
                r.font.name = "Times New Roman"

    # Authors side by side, up to three per row, like the IEEE template
    authors = [p for p in d.paragraphs if p.style.name == "Author"]
    if authors:
        per_row = min(len(authors), 3)
        rows = -(-len(authors) // per_row)
        grid = d.add_table(rows=rows, cols=per_row)
        grid.alignment = 1  # centered
        grid_el = grid._tbl
        authors[0]._element.addprevious(grid_el)
        for i, p in enumerate(authors):
            cell = grid.cell(i // per_row, i % per_row)
            cell._tc.remove(cell.paragraphs[0]._element)
            cell._tc.append(p._element)
            if i >= per_row:
                p.paragraph_format.space_before = Pt(10)
        # an empty centered paragraph after the grid carries the section break
        spacer = OxmlElement("w:p")
        grid_el.addnext(spacer)
        last_top = docx.text.paragraph.Paragraph(spacer, authors[0]._parent)
    else:
        last_top = next((p for p in d.paragraphs if p.style.name == "Title"), None)

    # Wide tables span the full page width; very wide ones get a landscape page
    import copy
    final_sect = body.find(qn("w:sectPr"))
    for p in list(d.paragraphs):
        mark = p.text.strip()
        if mark not in ("WIDESTART", "LANDSTART") or final_sect is None:
            continue
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
        before = copy.deepcopy(final_sect)          # ends the two-column part above
        btype = before.find(qn("w:type"))
        if btype is None:
            btype = OxmlElement("w:type")
            before.insert(0, btype)
        btype.set(qn("w:val"), "continuous")
        p._element.get_or_add_pPr().append(before)
        tbl = p._element.getnext()
        while tbl is not None and tbl.tag != qn("w:tbl"):
            tbl = tbl.getnext()
        if tbl is None:
            continue
        after_p = OxmlElement("w:p")
        tbl.addnext(after_p)
        sect = copy.deepcopy(final_sect)            # the table's own section
        for c in sect.findall(qn("w:cols")):
            sect.remove(c)
        one = OxmlElement("w:cols")
        one.set(qn("w:num"), "1")
        sect.append(one)
        stype = sect.find(qn("w:type"))
        if stype is None:
            stype = OxmlElement("w:type")
            sect.insert(0, stype)
        tblw = tbl.find(qn("w:tblPr")).find(qn("w:tblW"))
        tblw.set(qn("w:type"), "pct")
        tblw.set(qn("w:w"), "5000")
        if mark == "LANDSTART":
            stype.set(qn("w:val"), "nextPage")
            pg = sect.find(qn("w:pgSz"))
            w, h = pg.get(qn("w:w")), pg.get(qn("w:h"))
            pg.set(qn("w:w"), h)
            pg.set(qn("w:h"), w)
            pg.set(qn("w:orient"), "landscape")
            after_p.set("landscape", "1")
        else:
            stype.set(qn("w:val"), "continuous")
        ppr = OxmlElement("w:pPr")
        ppr.append(sect)
        after_p.append(ppr)
    # the section after a landscape page starts on a new portrait page
    sects = list(body.iter(qn("w:sectPr")))
    for prev, cur in zip(sects, sects[1:]):
        pg = prev.find(qn("w:pgSz"))
        if pg is not None and pg.get(qn("w:orient")) == "landscape":
            ctype = cur.find(qn("w:type"))
            if ctype is None:
                ctype = OxmlElement("w:type")
                cur.insert(0, ctype)
            ctype.set(qn("w:val"), "nextPage")

    # Citation problems as Word comments on the figure, table or reference
    def comment(paragraph, text):
        try:
            if paragraph.runs:
                d.add_comment(paragraph.runs, text=text, author="IEEE Formatter", initials="IF")
        except Exception:
            pass
    for kind, num, text in issues:
        if kind == "fig":
            target = next((p for p in d.paragraphs if p.text.strip().startswith(f"Fig. {num}.")), None)
        elif kind == "tab":
            label = ROMAN[num - 1] if num <= len(ROMAN) else str(num)
            target = next((p for p in d.paragraphs if p.text.strip().startswith(f"TABLE {label}.")), None)
        elif kind == "ref":
            target = next((p for p in d.paragraphs if p.text.strip().startswith(f"[{num}]")), None)
        else:
            target = next((p for p in d.paragraphs if p.style.name == "Title"), None)
        if target is not None:
            comment(target, text)

    # Title and authors across the full width, the rest in two columns
    final = body.find(qn("w:sectPr"))
    if last_top is not None and final is not None:
        import copy
        top = copy.deepcopy(final)
        for old in top.findall(qn("w:cols")):
            top.remove(old)
        one = OxmlElement("w:cols")
        one.set(qn("w:num"), "1")
        top.append(one)
        ppr = last_top._element.get_or_add_pPr()
        ppr.append(top)
        kind = final.find(qn("w:type"))
        if kind is None:
            kind = OxmlElement("w:type")
            final.insert(0, kind)
        if kind.get(qn("w:val")) != "nextPage":  # keep the new page after a landscape table
            kind.set(qn("w:val"), "continuous")
    d.save(path)


# ---------- Tables: fit IEEE columns, span both columns, or go landscape ----------
COL_CHARS = 58     # about how many 8 pt characters fit across one IEEE column (3.5 in)
PAGE_CHARS = 120   # across both columns (7.16 in)
LAND_CHARS = 165   # across a landscape page (9.3 in)


def table_width_chars(tabular):
    """Estimate how wide a tabular is, in characters, from its column spec and cells."""
    spec_m = re.search(r"\\begin\{tabular\*?\}(?:\{[^}]*\})?\{((?:[^{}]|\{[^{}]*\})*)\}", tabular)
    spec = spec_m.group(1) if spec_m else ""
    spec = re.sub(r"[@!>]\{[^}]*\}|\|", "", spec)
    kinds = re.findall(r"[lcrX]|[pmb]\{[^}]*\}", spec)
    body = tabular[spec_m.end():] if spec_m else tabular
    body = re.sub(r"\\(hline|toprule|midrule|bottomrule|cline\{[^}]*\})", "", body)
    rows = [r for r in re.split(r"\\\\", body) if "&" in r or r.strip()]
    ncols = max(len(kinds), max((r.count("&") + 1 for r in rows), default=1))
    widest = [0] * ncols
    for r in rows:
        for i, cell in enumerate(r.split("&")[:ncols]):
            plain = re.sub(r"\\[a-zA-Z]+\*?|[{}$\\]", "", cell).strip()
            widest[i] = max(widest[i], len(plain))
    total = 0
    for i in range(ncols):
        wraps = i < len(kinds) and kinds[i][0] in "pmbX"
        total += min(widest[i], 22) if wraps else widest[i]  # wrapped columns can be narrow
        total += 2
    return total, ncols, len(rows)


UNIT_CM = {"cm": 1.0, "mm": 0.1, "in": 2.54, "pt": 0.03515, "em": 0.35}


def stretch_text_columns(tabular, limit):
    """For a wide table, make wrapped text columns (p{...}) share the full width, in proportion."""
    m = re.search(r"(\\begin\{tabular\}\{)((?:[^{}]|\{[^{}]*\})*)(\})", tabular)
    if not m:
        return tabular
    spec = m.group(2)
    cols = re.findall(r"[pmb]\{([^}]*)\}|([lcr])", spec)
    widths = []
    for p_len, plain in cols:
        if not p_len:
            return tabular            # mixed column types: leave the author's layout, adjustbox keeps it safe
        u = re.match(r"([\d.]+)\s*(cm|mm|in|pt|em)", p_len)
        if not u:
            return tabular
        widths.append(float(u.group(1)) * UNIT_CM[u.group(2)])
    total, n = sum(widths), len(widths)
    usable = 0.98 - 0.024 * n          # leave room for the space between columns
    new_spec, i = "", 0

    def repl(c):
        nonlocal i
        frac = widths[i] / total * usable
        i += 1
        return f"{c.group(1)}{{{frac:.3f}{limit}}}"
    new_spec = re.sub(r"([pmb])\{[^}]*\}", repl, spec)
    return tabular[:m.start(2)] + new_spec + tabular[m.end(2):]


def fix_tables(latex):
    """IEEE table layout: one column if it fits, both columns if wider, landscape page if very wide.
    Never lets a table run into the other column. Table text is 8 pt."""
    used = {"adjust": False, "rotate": False}

    def place(m):
        env, opts, body = m.group(1), m.group(2) or "", m.group(3)
        tab = re.search(r"\\begin\{tabular\*?\}.*?\\end\{tabular\*?\}", body, re.S)
        if not tab:
            return m.group(0)
        width, ncols, nrows = table_width_chars(tab.group(0))
        if width > PAGE_CHARS * 1.15 or ncols >= 9:
            new_env, limit = "sidewaystable", r"\textheight"
            used["rotate"] = True
        elif width > COL_CHARS or ncols >= 5 or env.endswith("*"):
            new_env, limit = "table*", r"\textwidth"
        else:
            new_env, limit = "table", r"\columnwidth"
        used["adjust"] = True
        tabular = tab.group(0)
        if new_env != "table":
            tabular = stretch_text_columns(tabular, limit)
        inner = body.replace(tab.group(0), "\\begin{adjustbox}{max width=" + limit + "}\n"
                             + tabular + "\n\\end{adjustbox}")
        if "\\footnotesize" not in inner:
            inner = re.sub(r"(\\centering)", r"\1\n\\footnotesize", inner, count=1) \
                if "\\centering" in inner else "\\centering\n\\footnotesize" + inner
        place_opt = "" if new_env == "sidewaystable" else "[!t]"
        return "\\begin{" + new_env + "}" + place_opt + inner + "\\end{" + new_env + "}"

    latex = re.sub(r"\\begin\{(table\*?|sidewaystable)\}(\[[^\]]*\])?(.*?)\\end\{\1\}", place, latex, flags=re.S)
    extra = ""
    if used["adjust"] and "{adjustbox}" not in latex.split("\\begin{document}")[0]:
        extra += "\\usepackage{adjustbox}\n"
    if used["rotate"] and "{rotating}" not in latex.split("\\begin{document}")[0]:
        extra += "\\usepackage{rotating}\n"
    if extra:
        latex = latex.replace("\\begin{document}", extra + "\\begin{document}", 1)
    return latex


# ---------- Citation check: figures, tables and references must be cited ----------
def reorder_references(latex):
    """IEEE numbers references in order of first citation; reorder the list to match."""
    m = re.search(r"(\\begin\{thebibliography\}\{[^}]*\})(.*?)(\\end\{thebibliography\})", latex, re.S)
    if not m:
        return latex
    parts = re.split(r"(?=\\bibitem)", m.group(2))
    head, items = parts[0], [p for p in parts[1:] if p.strip()]
    key_of = lambda it: re.match(r"\\bibitem(?:\[[^\]]*\])?\{([^}]*)\}", it).group(1).strip()
    order = []
    for group in re.findall(r"\\cite\{([^}]*)\}", latex[:m.start()]):
        for k in group.split(","):
            k = k.strip()
            if k and k not in order:
                order.append(k)
    rank = {k: i for i, k in enumerate(order)}
    try:
        items.sort(key=lambda it: rank.get(key_of(it), len(order)))
    except AttributeError:
        return latex
    items = [it.rstrip() + "\n" for it in items]
    return latex[:m.start()] + m.group(1) + head + "".join(items) + m.group(3) + latex[m.end():]


def check_citations(latex):
    """List figures, tables and references that are not cited (or cited too late)."""
    issues = []
    body = latex.split("\\begin{document}")[-1]
    fig = tab = 0
    for m in re.finditer(r"\\begin\{(figure\*?|table\*?|sidewaystable)\}(.*?)\\end\{\1\}", body, re.S):
        is_fig = m.group(1).startswith("figure")
        if is_fig:
            fig += 1
            name, kind, num = f"Fig. {fig}", "fig", fig
        else:
            tab += 1
            name, kind, num = f"Table {ROMAN[tab - 1] if tab <= len(ROMAN) else tab}", "tab", tab
        lab = re.search(r"\\label\{([^}]*)\}", m.group(2))
        if not lab:
            issues.append((kind, num, f"{name} has no label, so the text cannot cite it. Add a citation such as "
                                      f"\"as shown in {name}\" before it appears."))
            continue
        refs = [r.start() for r in re.finditer(r"\\(?:auto|c)?ref\{" + re.escape(lab.group(1)) + r"\}", body)]
        refs = [r for r in refs if not (m.start() <= r < m.end())]
        if not refs:
            issues.append((kind, num, f"{name} is never cited in the text. IEEE requires every "
                                      f"{'figure' if is_fig else 'table'} to be cited before it appears."))
        elif min(refs) > m.start():
            issues.append((kind, num, f"{name} is first cited after it appears. IEEE requires the citation "
                                      f"to come before the {'figure' if is_fig else 'table'}."))
    keys = [k.strip() for k in re.findall(r"\\bibitem(?:\[[^\]]*\])?\{([^}]*)\}", body)]
    cited = set()
    for group in re.findall(r"\\cite\{([^}]*)\}", body):
        cited.update(k.strip() for k in group.split(","))
    for i, k in enumerate(keys):
        if k not in cited:
            issues.append(("ref", i + 1, f"Reference [{i + 1}] is never cited in the text. IEEE requires every "
                                         f"reference to be cited at least once."))
    for k in sorted(cited - set(keys)):
        if k:
            issues.append(("cite", 0, f"The text cites \"{k}\", but there is no matching entry in the reference list."))
    return issues


def mark_issues_in_latex(latex, issues):
    """Put each problem as a % CHECK comment next to the item in the .tex file."""
    body_start = latex.find("\\begin{document}")
    fig = tab = 0
    out, pos = [], 0
    for m in re.finditer(r"\\begin\{(figure\*?|table\*?|sidewaystable)\}", latex[body_start:]):
        start = body_start + m.start()
        if m.group(1).startswith("figure"):
            fig += 1
            notes = [t for k, n, t in issues if k == "fig" and n == fig]
        else:
            tab += 1
            notes = [t for k, n, t in issues if k == "tab" and n == tab]
        out.append(latex[pos:start])
        out.extend(f"% CHECK: {t}\n" for t in notes)
        pos = start
    out.append(latex[pos:])
    latex = "".join(out)
    count = [0]

    def bib(m):
        count[0] += 1
        notes = [t for k, n, t in issues if k == "ref" and n == count[0]]
        return "".join(f"% CHECK: {t}\n" for t in notes) + m.group(0)
    return re.sub(r"\\bibitem(?:\[[^\]]*\])?\{[^}]*\}", bib, latex)


def build_outputs(latex, names, images, issues=()):
    """Make the PDF and Word files at the same time, with the figures in place."""
    with tempfile.TemporaryDirectory() as tmp:
        with open(os.path.join(tmp, "main.tex"), "w", encoding="utf-8") as f:
            f.write(latex)
        for name, (b, e) in zip(names, images):
            with open(os.path.join(tmp, name), "wb") as f:
                f.write(b)

        def make_pdf():
            if shutil.which("pdflatex") is None:
                return None, ("PDF: LaTeX is not installed on the server. Check that packages.txt "
                              "is in GitHub with exactly that name, then reboot the app.")
            try:
                for attempt in range(3):
                    run = subprocess.run(["pdflatex", "-interaction=nonstopmode", "main.tex"],
                                         cwd=tmp, capture_output=True, text=True, timeout=180)
                    # a second run is only needed when LaTeX asks for it (numbers for references)
                    if "Rerun to get" not in run.stdout and "undefined references" not in run.stdout:
                        break
                pdf_path = os.path.join(tmp, "main.pdf")
                if os.path.exists(pdf_path):
                    with open(pdf_path, "rb") as f:
                        return f.read(), None
                errors = [l for l in run.stdout.splitlines() if l.startswith("!")]
                return None, "PDF: LaTeX stopped with: " + " | ".join(errors[:5] or [run.stdout[-800:]])
            except Exception as e:
                return None, f"PDF: {e}"

        def make_word():
            notes = []
            try:
                extra = [f"--resource-path={tmp}"]
                try:
                    extra.append(f"--reference-doc={make_reference_docx(tmp)}")
                except Exception as e:
                    notes.append(f"Word template (file still made with plain styles): {e}")
                word_tex = os.path.join(tmp, "word.tex")
                with open(word_tex, "w", encoding="utf-8") as f:
                    f.write(latex_for_word(latex))
                docx_path = os.path.join(tmp, "ieee_paper.docx")
                pypandoc.convert_file(word_tex, "docx", outputfile=docx_path, extra_args=extra)
                finish_word(docx_path, issues)
                with open(docx_path, "rb") as f:
                    return f.read(), notes
            except Exception as e:
                return None, notes + [f"Word: {str(e)[-800:]}"]

        with ThreadPoolExecutor(max_workers=2) as pool:
            pdf_job, word_job = pool.submit(make_pdf), pool.submit(make_word)
            pdf_bytes, pdf_problem = pdf_job.result()
            docx_bytes, word_problems = word_job.result()
    problems = ([pdf_problem] if pdf_problem else []) + word_problems
    return pdf_bytes, docx_bytes, problems


st.title("Free IEEE Paper Formatter")
st.write("Upload an unformatted paper with figures and get it back in IEEE conference format "
         "as LaTeX, Word and PDF.")
uploaded = st.file_uploader("Upload your paper", type=["docx", "pdf"])
speed = st.radio("Speed", ["Fast (recommended)", "Best quality (slower)"], horizontal=True,
                 help="Fast uses Gemini's quickest models. Best quality uses larger models and takes longer.")

if uploaded and st.button("Format my paper"):
    data = uploaded.read()
    fast = speed.startswith("Fast")
    key = hashlib.sha256(data + speed.encode()).hexdigest()
    cache = st.session_state.setdefault("done", {})  # only this visitor's own papers, never shared
    if key in cache:
        st.session_state["out"] = cache[key]
    else:
        with st.status("Formatting your paper...", expanded=True) as status:
            started = time.time()
            clock = [started]

            def took():
                now = time.time()
                spent, clock[0] = now - clock[0], now
                return f"({spent:.0f} s)"

            st.write("1/4 Reading the paper and its figures")
            if uploaded.name.lower().endswith(".docx"):
                text, images = read_docx(data)
            else:
                text, images = read_pdf(data)
            images = [(b, e) for b, e in images if e in MIME]  # PNG and JPEG only
            st.caption(f"Read {len(text.split()):,} words and {len(images)} figures {took()}")

            st.write("2/4 Checking figure quality")
            fixed, fig_notes = [], []
            for i, (b, e) in enumerate(images):
                nb, ne, note = enhance_figure(b, e, i + 1)
                fixed.append((nb, ne))
                if note:
                    fig_notes.append(note)
            images = fixed
            names = [f"fig{i+1}.{e}" for i, (b, e) in enumerate(images)]
            prompt = PROMPT.replace("FIGLIST", ", ".join(names) or "none")
            st.caption(f"Figures checked {took()}")

            st.write("3/4 Formatting with Gemini (the longest step)")
            live = st.empty()
            contents = [prompt + text]
            contents += [types.Part.from_bytes(data=small_copy(b), mime_type="image/jpeg") for b, e in images]
            answer = ask_gemini(contents, lambda n: live.caption(f"Written so far: about {n // 5:,} words"), fast)
            live.caption(f"Gemini finished {took()}")
            latex = answer.replace("```latex", "").replace("```", "").strip()
            latex = fix_tables(reorder_references(latex))
            issues = check_citations(latex)
            latex = mark_issues_in_latex(latex, issues)

            st.write("4/4 Making the PDF and Word files")
            pdf_bytes, docx_bytes, problems = build_outputs(latex, names, images, issues)
            st.caption(f"Files made {took()}")
            status.update(label=f"Formatting finished in {time.time() - started:.0f} seconds",
                          state="complete", expanded=False)
        cache[key] = (latex, pdf_bytes, docx_bytes, problems, fig_notes, issues)
        # Keep the results so they stay on screen after a download button is clicked
        st.session_state["out"] = cache[key]

if "out" in st.session_state:
    latex, pdf_bytes, docx_bytes, problems, fig_notes, issues = st.session_state["out"]
    st.success("Done! Download your formatted paper below.")
    col1, col2, col3 = st.columns(3)
    col1.download_button("Download LaTeX (.tex)", latex.encode("utf-8"),
                         file_name="ieee_paper.tex", mime="application/x-tex")
    if docx_bytes:
        col2.download_button("Download Word (.docx)", docx_bytes, file_name="ieee_paper.docx",
                             mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    else:
        col2.warning("Word file could not be made for this paper.")
    if pdf_bytes:
        col3.download_button("Download PDF", pdf_bytes, file_name="ieee_paper.pdf",
                             mime="application/pdf")
    else:
        col3.warning("PDF could not be made. Open the .tex file in Overleaf instead.")
    st.caption("The PDF is the exact IEEE layout. The Word file uses IEEE fonts, sizes, margins and two "
               "columns, but Word cannot copy every detail. Search the .tex file for MISSING, CHECK and "
               "FORMAT REPORT to see what the author should review.")
    if issues:
        with st.expander(f"Citation check: {len(issues)} item(s) to fix", expanded=True):
            st.caption("These are also added as comments in the Word file and as % CHECK lines in the .tex file.")
            for kind, num, text in issues:
                st.warning(text)
    else:
        st.info("Citation check: every figure, table and reference is cited in the text.")
    if fig_notes:
        with st.expander("Figure quality", expanded=True):
            for n in fig_notes:
                st.text(n)
    if problems:
        with st.expander("Why some files could not be made", expanded=True):
            for p in problems:
                st.text(p)
    with st.expander("Show the LaTeX code"):
        st.code(latex, language="latex")
