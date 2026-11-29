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


def read_docx(data):
    d = docx.Document(io.BytesIO(data))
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
    if text:
        images = []
        for rel in d.part.rels.values():
            if "image" in rel.reltype:
                ext = rel.target_part.partname.split(".")[-1].lower()
                images.append((rel.target_part.blob, ext))
        return text, images
    text = "\n".join(p.text for p in d.paragraphs)
    # Keep table contents too, so tables are not lost
    for t in d.tables:
        text += "\n[TABLE]\n" + "\n".join(" | ".join(c.text for c in row.cells) for row in t.rows)
    images = []
    for rel in d.part.rels.values():
        if "image" in rel.reltype:
            ext = rel.target_part.partname.split(".")[-1].lower()
            images.append((rel.target_part.blob, ext))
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


def finish_word(path):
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
        kind.set(qn("w:val"), "continuous")
    d.save(path)


def build_outputs(latex, names, images):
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
                finish_word(docx_path)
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

            st.write("4/4 Making the PDF and Word files")
            pdf_bytes, docx_bytes, problems = build_outputs(latex, names, images)
            st.caption(f"Files made {took()}")
            status.update(label=f"Formatting finished in {time.time() - started:.0f} seconds",
                          state="complete", expanded=False)
        cache[key] = (latex, pdf_bytes, docx_bytes, problems, fig_notes)
        # Keep the results so they stay on screen after a download button is clicked
        st.session_state["out"] = cache[key]

if "out" in st.session_state:
    latex, pdf_bytes, docx_bytes, problems, fig_notes = st.session_state["out"]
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
