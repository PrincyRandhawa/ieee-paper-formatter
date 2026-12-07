"""
Free IEEE Paper Formatter
-------------------------
Upload an unformatted paper (.docx or .pdf) and get it back in IEEE conference format as
LaTeX, Word and PDF, built on the official IEEE conference templates:

  * LaTeX / PDF: IEEE-conference-template-062824 (IEEEtran.cls v1.8b)
  * Word:        conference-template-letter.docx / conference-template-a4.docx

Files that must sit next to this app.py in the GitHub repository:
  app.py, requirements.txt, packages.txt, IEEEtran.cls,
  ieee_template_letter.docx, ieee_template_a4.docx
"""
import copy
import hashlib
import html
import io
import os
import re
import shutil
import subprocess
import tempfile
import time
import zipfile
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import docx
import docx.text.paragraph
import gc
import threading
import fitz  # PyMuPDF
import pypandoc
import streamlit as st
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Pt
from google import genai
from google.genai import types
from PIL import Image, ImageFilter, ImageStat

try:
    import numpy as np  # installed with Streamlit; used to measure the text size inside figures
except Exception:
    np = None

APP_DIR = Path(__file__).resolve().parent
WORD_TEMPLATES = {"letter": APP_DIR / "ieee_template_letter.docx", "a4": APP_DIR / "ieee_template_a4.docx"}
IEEETRAN_CLS = APP_DIR / "IEEEtran.cls"
IEEETRAN_BST = APP_DIR / "IEEEtran.bst"      # official IEEE BibTeX style (IEEEtranBST2, v1.12)
IEEE_ABRV_BIB = APP_DIR / "IEEEabrv.bib"     # official IEEE journal-name abbreviations

ROMAN = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "XIII", "XIV", "XV",
         "XVI", "XVII", "XVIII", "XIX", "XX"]


def roman(n):
    return ROMAN[n - 1] if 0 < n <= len(ROMAN) else str(n)


# =============================================================================================
# 1. Gemini
# =============================================================================================
client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])

MODELS = ["gemini-3.8-flash", "gemini-3.7-flash", "gemini-3.6-flash", "gemini-3.5-flash", "gemini-3-flash-preview",
          "gemini-flash-latest"]   # Gemini 2.5 models are closed to new users, so they are no longer tried
FAST_MODELS = ["gemini-3.5-flash-lite", "gemini-3.1-flash-lite"] + [m for m in MODELS if "lite" not in m]

FAST = types.GenerateContentConfig(temperature=0.2, max_output_tokens=65536,
                                   thinking_config=types.ThinkingConfig(thinking_budget=0))
BEST = types.GenerateContentConfig(temperature=0.2, max_output_tokens=65536,
                                   thinking_config=types.ThinkingConfig(thinking_budget=1024))


@st.cache_resource
def model_memory():
    """Remembers which Gemini model worked, so later papers skip the ones that fail."""
    return {"fast": None, "best": None}


def ask_gemini(contents, show_progress=None, fast=True):
    memory = model_memory()
    mode = "fast" if fast else "best"
    models = FAST_MODELS if fast else MODELS
    order = [m for m in [memory[mode]] if m] + [m for m in models if m != memory[mode]]
    settings = FAST if fast else BEST
    errors = []   # (model, code, short text): shown at the end so the real reason is visible
    for model in order:
        waited = False
        config_i = 0
        while config_i < 2:
            config = (settings, None)[config_i]  # if a model rejects these settings, retry it plainly
            try:
                parts = []
                for chunk in client.models.generate_content_stream(model=model, contents=contents, config=config):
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
                code = getattr(e, "code", None)
                if code in (400, 401) and "API key" in str(e):
                    st.error("Gemini rejected the API key. Check the GEMINI_API_KEY secret in Streamlit settings.")
                    st.caption(f"Details: {e}")
                    st.stop()
                if code == 400 and config is not None:
                    config_i += 1
                    continue
                if code in (429, 500, 502, 503, 504) and not waited:
                    waited = True          # a busy moment or the per-minute limit: wait a little and try this model again
                    time.sleep(20 if code == 429 else 8)
                    continue
                errors.append((model, code, str(e).replace("\n", " ")[:160]))
                break  # 403, 404, 429 or other: try the next model
    codes = [c for _, c, _ in errors]
    if 429 in codes:
        st.error("The free Gemini limit is used up for now (per minute or per day). Please wait a few minutes and try again, "
                 "or use a Gemini key with billing turned on.")
    elif codes and all(c == 404 for c in codes):
        st.error("Google no longer offers the Gemini models this app tries. The model list in app.py needs updating - "
                 "please send the details below to the person who maintains the app.")
    else:
        st.error("None of the Gemini models worked. Details for each model are below.")
    for m, c, t in errors:
        st.caption(f"{m}: {c} {t}")
    st.stop()


# =============================================================================================
# 2. The IEEE rules given to Gemini (taken from the official IEEE conference templates)
# =============================================================================================
PROMPT = r"""You are an expert IEEE conference paper formatter. Convert the paper below into ONE complete,
compilable LaTeX file that follows the official IEEE conference template (IEEE-conference-template-062824,
IEEEtran.cls) and the IEEE Editorial Style Manual.

GOLDEN RULE: do not change the scientific content, data, numbers, results, claims or meaning. Fix format,
structure, style and language mechanics only. Never invent authors, affiliations, emails, data, figures,
tables, equations or references. Where required information is missing, put a LaTeX comment line
"% MISSING: <what>" at that place and continue. Remove ALL template guidance text (e.g., "Conference Paper
Title*", "dept. name of organization (of Aff.)", "email address or ORCID", "Identify applicable funding agency").

=== 1. FILE STRUCTURE (copy this preamble exactly; add a package only if the paper truly needs it,
    e.g., multirow, booktabs, algorithm, url) ===
\documentclass[conference]{IEEEtran}
\IEEEoverridecommandlockouts
\usepackage{cite}
\usepackage{amsmath,amssymb,amsfonts}
\usepackage{algorithmic}
\usepackage{graphicx}
\usepackage{textcomp}
\usepackage{xcolor}
\begin{document}
\bstctlcite{IEEEexample:BSTcontrol}
\title{...}            (add \thanks{...} inside \title only for a funding note the paper actually has)
\author{...}
\maketitle
\begin{abstract} ... \end{abstract}
\begin{IEEEkeywords} ... \end{IEEEkeywords}
\section{Introduction} ... body sections ...
\section*{Acknowledgment} ... (ONLY if the paper has acknowledgment text; otherwise omit it entirely)
\bibliographystyle{IEEEtran}
\bibliography{IEEEabrv,refs}
\end{document}
(then the FORMAT REPORT and the BibTeX entries, see 12 and 13)
Never use: \usepackage{geometry}, \fontsize, \small/\large for text, \vspace, \hspace, \setlength,
\linespread, \newpage, \clearpage, \pagestyle, hyperref, titlesec, caption, subcaption, fancyhdr, color text,
the eqnarray environment, or a thebibliography environment. IEEEtran sets all margins, column widths, line spaces and
fonts - do not alter them.

=== 2. TITLE ===
- Title Case (capitalize major words; lowercase articles, short prepositions and conjunctions unless first).
  In a title, if "that uses" can replace "using", capitalize "Using".
- Concise and specific. No symbols, special characters, footnotes, citations or math in the title.
- No subtitles (they are not captured by IEEE Xplore). Avoid abbreviations unless unavoidable.

=== 3. AUTHORS AND AFFILIATIONS (exact template format) ===
\author{\IEEEauthorblockN{Given-Name Surname}
\IEEEauthorblockA{\textit{Department Name} \\
\textit{Organization Name}\\
City, Country \\
email address or ORCID}
\and
\IEEEauthorblockN{...} ...}
- One block per author, in the original order (left to right, then the next line); never group authors by
  affiliation or list them in columns. The class is designed for up to six authors; keep all of them.
- Full name as written; no titles (Dr., Prof.), no degrees, no ordinal prefixes ("1st").
- Keep affiliations succinct: department, then organization (both italic), then "City, Country"
  (city name, not a state code: "Pune, India", not "MH, India"), then email.
- Missing department/organization/city/country/email: leave that line out and add % MISSING: <item> for <name>.

=== 4. ABSTRACT AND INDEX TERMS ===
- Abstract: one paragraph, 150-250 words, self-contained: problem, method, main results (key numbers), conclusion.
  No symbols, special characters, footnotes, citations, equations or math. Define abbreviations or avoid them.
- \begin{IEEEkeywords}: 4-6 terms, alphabetical order, separated by commas, first letter of the first term
  capitalized, the rest lowercase except proper nouns and acronyms; no full stop at the end.

=== 5. HEADINGS ===
- Do not number heads yourself; IEEEtran numbers them. Level 1 \section{} (I., II. in small caps),
  level 2 \subsection{} (A., B. italic), level 3 \subsubsection{} (1), 2) italic), level 4 \paragraph{}.
- If there are not at least two subtopics, do not introduce subheads. Never skip a level.
- Component heads: \section*{Acknowledgment} (American spelling, singular). References come from
  \bibliography (IEEEtran.bst prints the References heading; do not add one).
- Do not use abbreviations in heads unless unavoidable.
- Order (keep the author's own section names when they fit; never invent missing content):
  Introduction; Related Work (Literature Review); Methodology (Proposed Method / Research Design / System Model);
  Results and Discussion; Conclusion (and Future Work); Acknowledgment; References.
- Put every section label right after its \section: \section{Related Work}\label{sec:related}.

=== 6. INTRODUCTION, LITERATURE REVIEW, METHODOLOGY ===
- Introduction: background, problem, gap, contributions (keep an itemize list if the authors list them),
  and a closing paragraph on the paper organization ("Section~\ref{sec:related} reviews ...").
- Literature review: every statement about other work carries a citation \cite{}. No new works or claims.
- Methodology holds ALL method material: architecture, models, algorithms, equations of the method, setups.
  If method material (e.g., "Goal-Based Architecture", "Proposed Model", "System Architecture") appears inside
  Results, MOVE it to the Methodology section unchanged and note it in the FORMAT REPORT.
- Keep every technical step, parameter and setting. Flag vague steps with % CHECK: unclear step.

=== 7. RESULTS AND DISCUSSION ===
- Its own numbered section \section{Results and Discussion} after Methodology and before Conclusion
  (or two sections "Results" then "Discussion" if the paper has both).
- Subsections where the content exists: Experimental Setup; Results; Comparison with Existing Methods;
  Discussion; Limitations. Results found elsewhere move here unchanged.
- Every number, unit, table and figure exactly as given; never round, recompute or invent.
- Introduce each figure/table in the text before it appears and state what it shows (trend, best/worst, key
  numbers). Define metrics at first use. Cite compared methods.
- Past tense for what was done/observed; present tense for what figures show and for interpretation.

=== 8. WRITING STYLE (from the IEEE template) ===
- American English ("optimized", "behavior", "acknowledgment"). Define abbreviations and acronyms the first
  time they are used in the text, even after defining them in the abstract (IEEE, SI, ac, dc, rms need none).
- SI units preferred; do not mix SI and CGS; do not mix spelled units and abbreviations; spell out units in
  text ("a few henries"); a zero before decimal points ("0.25"); "cm\textsuperscript{3}", not "cc".
- "data" is plural; "et al." has no period after "et"; "i.e." = "that is", "e.g." = "for example";
  "inset" not "insert"; "alternatively" not "alternately"; no "essentially" for "approximately";
  "non" joined to its word without a hyphen; affect/effect, complement/compliment, discreet/discrete,
  principal/principle, imply/infer used correctly. Constants like $\mu_{0}$ use a zero subscript.
- Quotation marks: periods and commas inside quotes only for a complete thought or name; punctuation outside
  quotes used for highlighting; parenthetical phrase at sentence end punctuated outside the parenthesis.
- Footnotes: avoid; never in the abstract or references.

=== 9. EQUATIONS (IEEE template rules) ===
- Number ALL displayed equations consecutively: \begin{equation} ... \label{eq:name} \end{equation}
  (never \[ \], $$ $$, equation* or eqnarray). Multi-line: align (one number per line) or IEEEeqnarray.
  Never number by section, never (2.1).
- Make equations compact: use the solidus ( / ), the exp function, or appropriate exponents.
- Italicize Roman symbols for quantities and variables (math mode does this); vectors/matrices \mathbf{};
  functions upright (\sin, \log, \exp, \max); multi-letter names and label subscripts upright with
  \mathrm{} or \text{} (x_{\mathrm{max}}, \mathrm{SNR}); units upright with a thin space.
- Use a long dash (true minus in math mode) for a minus sign, never a hyphen.
- Punctuate equations with commas or periods when they are part of a sentence (inside the equation).
- Define every symbol before or immediately after the equation, as ONE running sentence:
  "where $x$ is ..., $y$ is ..., and $z$ is ..." - never a bulleted or itemized list of definitions, and no
  colon before an equation unless grammar needs one. A defining relation (e.g., "U = aX + bY") is itself a
  numbered display equation, never a bullet item.
- Cite equations with \eqref{eq:name} (prints "(1)"), NOT "Eq.~\eqref{}" or "equation \eqref{}", except at
  the beginning of a sentence: "Equation \eqref{eq:name} is ...". Never type equation numbers by hand.
- Use the same symbol for the same quantity throughout.
- Rebuild every equation exactly. If PDF extraction garbled one, reconstruct it only when the meaning is
  certain and add % CHECK: equation reconstructed above it; otherwise % MISSING: equation.

=== 10. FIGURES (IEEE template rules) ===
The figure images are saved as: FIGLIST. Each one already sits in the paper text as \includegraphics{FILE} at
its original place, next to its original caption, and the images are also attached in the same order.
- Use exactly those file names. Keep every image with the caption that is next to it in the original; never
  give an image another figure's caption, never swap or re-order images, never use an image that is not in the
  text, and never leave one out. Images that are parts of one figure ((a), (b)) go in the same figure.
- Each figure:
  \begin{figure}[!t]
  \centering
  \includegraphics[width=\columnwidth]{FILENAME}
  \caption{Caption text.}
  \label{fig:name}
  \end{figure}
  Put every figure in ONE column (figure, width=\columnwidth), even a large one: the formatter fits it, with its
  caption, inside the column, and spans both columns only for very wide images so they never become too small.
- \label always AFTER \caption. Captions BELOW figures, sentence case, ending with a full stop; the class prints
  "Fig. 1." - never type it. Rewrite the author's caption in this style; if a figure has no caption, look at
  the image and write a short accurate one.
- Insert figures after they are cited in the text; place each right after the paragraph that first cites it
  (they float to the top or bottom of a column). Number them in the order first cited.
- Cite as "Fig.~\ref{fig:name}" - even at the beginning of a sentence. Never "Figure 2", "below figure".
  Delete old caption lines and old "Figure N:" text from the body. If a figure is never mentioned, add
  "as shown in Fig.~\ref{fig:name}" to the paragraph it fits best and note it in the FORMAT REPORT.
- Axis labels: words, not symbols; units in parentheses, e.g., "Magnetization (A/m)", "Temperature (K)".

=== 11. TABLES (IEEE template rules) ===
  \begin{table}[!t]
  \caption{Table Title in Title Case}
  \label{tab:name}
  \centering
  \begin{tabular}{|l|c|c|}
  \hline
  \textbf{Head} & \textbf{Head} & \textbf{Head} \\
  \hline
  copy & copy & copy \\
  \hline
  \end{tabular}
  \end{table}
- Table heads (captions) ABOVE tables, Title Case, no full stop; the class prints "TABLE I" (Roman numerals).
- Column heads bold; sub-heads bold italic; \multicolumn/\cline as needed; table footnotes use superscript
  letters ($^{\mathrm{a}}$) with the note in a last \multicolumn row.
- Number tables in the order first cited; cite as "Table~\ref{tab:name}" BEFORE the table appears.
- Keep every value exactly as given; units in column heads in parentheses.
- Wide tables are fine: the formatter automatically sets their width and spans both columns (upright, never
  rotated). Just keep the full content; do not use sidewaystable or rotated text.

=== 12. CITATIONS AND REFERENCES (IEEE template + official IEEEtran.bst) ===
- Number citations consecutively within brackets with \cite{refN}; numbered in order of FIRST citation.
  The sentence punctuation follows the bracket ("... as shown in [3].").
- Refer simply to the number: "in [3]" - not "Ref. [3]" or "reference [3]" except at the start of a sentence
  ("Reference [3] was the first ..."). Multiple: \cite{ref2,ref3,ref4}. No author-year style.
- The reference list is produced by the official IEEE BibTeX style IEEEtran.bst. Therefore:
  * Right after \begin{document} put:  \bstctlcite{IEEEexample:BSTcontrol}
  * Where the references go (after the Acknowledgment) put:
      \bibliographystyle{IEEEtran}
      \bibliography{IEEEabrv,refs}
  * Do NOT write a thebibliography environment.
  * After \end{document} (and after the FORMAT REPORT), write every reference as a BibTeX entry between the
    lines "% BIBTEX BEGIN" and "% BIBTEX END", one entry per reference, keys refN matching the \cite keys.
- BibTeX entry rules (IEEEtran_bst_HOWTO):
  * Types: @article (journal), @inproceedings (conference paper), @book, @incollection (book chapter),
    @phdthesis, @mastersthesis, @techreport, @patent, @standard, @manual, @electronic (web page),
    @misc (arXiv preprints, code, data sets, anything else).
  * author = "Given-Name Surname and Given-Name Surname and ..." - ALL authors, full names if known, separated by
    " and ". Never write "et al." or "and others" yourself (unless the source gives no more names); IEEEtran.bst
    applies the template rule automatically (all names unless six or more, then "A. Author et al.").
  * title = "Title in the original capitalization" - protect acronyms and proper nouns with braces:
    "Self-reflection in {LLM} agents". IEEEtran.bst sets the IEEE quotation style.
  * journal: for IEEE journals use the IEEEabrv.bib macro WITHOUT quotes if you are certain of it
    (e.g., journal = IEEE_J_PAMI, IEEE_J_SP, IEEE_J_COM, IEEE_J_IT, IEEE_J_AC, IEEE_J_NN, IEEE_J_IP);
    otherwise the IEEE-abbreviated name in quotes (journal = "IEEE Access", journal = "Phil. Trans. Roy. Soc.
    London").
  * booktitle = "Proc. {IEEE} Int. Conf. ..." (abbreviated as IEEE does); address = "City, Country".
  * volume, number, pages = "529--551", month = jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec (no quotes),
    year = "2020"; doi = "..." when known.
  * Accepted but not published: note = "in press" (year may be omitted). Submitted: note = "unpublished".
  * arXiv: @misc{refN, author = "...", title = "...", howpublished = "arXiv:1312.6114", year = "2013",
    url = "https://arxiv.org/abs/1312.6114"}
  * Code/GitHub: @misc{..., howpublished = "GitHub repository", year = "...", url = "https://github.com/..."}
  * Data set: @misc{..., title = "...", howpublished = "Publisher", month = aug, year = "2013",
    note = "DOI: 10.3886/ICPSR30122.v2"}
  * Web page: @electronic{..., author = "...", title = "...", organization = "Site", url = "...",
    urldate = "2026-11-30"} (use the accessed date the paper gives).
  * Keep every detail the paper gives; never invent volumes, pages, DOIs or URLs. Missing details: put
    note = "MISSING: <what>" in that entry.
- Every reference must be cited at least once in the text. If one is never cited, add the \cite to the sentence
  where its topic is discussed; if none fits, keep the entry and list it in the FORMAT REPORT. Never invent or
  delete references.

=== 13. FINAL REPORT ===
After \end{document}, add a comment block "% FORMAT REPORT:" listing every change a reviewer should check:
moved sections, citations added, captions written, abstract length adjusted, and all MISSING items.

=== 14. SUSTAINABLE DEVELOPMENT GOALS (suggestions only, NOT in the paper) ===
After the FORMAT REPORT, list the 4-5 United Nations Sustainable Development Goals (SDGs) that this paper's own
work most directly supports, best first, between the lines "% SDG BEGIN" and "% SDG END", one per line, exactly:
% SDG <number 1-17>
Give only the goal numbers. Do NOT put anything about SDGs into the paper itself.

Return ONLY the LaTeX code, followed by the FORMAT REPORT, the SDG numbers and the BibTeX block.

PAPER:
"""


# =============================================================================================
# 3. Reading the uploaded paper
# =============================================================================================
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
    ("http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes",
     "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"),
]


def strict_values_to_transitional(xml):
    """Strict Word files store sizes as '8pt' and alignment as start/end; normal Word files use
    twentieths of a point and left/right. Convert so every Word version opens the result."""
    xml = re.sub(r'(w:[A-Za-z]+)="(-?\d+(?:\.\d+)?)pt"',
                 lambda m: f'{m.group(1)}="{int(round(float(m.group(2)) * 20))}"', xml)
    xml = re.sub(r'(<w:(?:jc|tab|lvlJc|tblJc)\b[^>]*w:val=")start"', r'\1left"', xml)
    xml = re.sub(r'(<w:(?:jc|tab|lvlJc|tblJc)\b[^>]*w:val=")end"', r'\1right"', xml)
    xml = re.sub(r'(<w:(?:ind|tblInd)\b[^>]*?)\bw:start(Chars)?=', r'\1w:left\2=', xml)
    xml = re.sub(r'(<w:(?:ind|tblInd)\b[^>]*?)\bw:end(Chars)?=', r'\1w:right\2=', xml)
    # cell margins and borders use <w:start>/<w:end>; numbering's "start at" value (<w:start w:val="1"/>) must stay
    xml = re.sub(r'<w:start(?=\s[^>]*w:(?:w|sz|type|space|color)=)', '<w:left', xml)
    xml = re.sub(r'<w:end(?=\s[^>]*w:(?:w|sz|type|space|color)=)', '<w:right', xml)
    return xml


def normalize_docx(data):
    """Convert a 'Strict Open XML' Word file (IEEE's own templates use it) into a normal one."""
    src = zipfile.ZipFile(io.BytesIO(data))
    if not any(b"purl.oclc.org/ooxml" in src.read(n) for n in src.namelist() if n.endswith((".rels", ".xml"))):
        return data
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for item in src.infolist():
            part = src.read(item.filename)
            if item.filename.endswith((".xml", ".rels")):
                for old, new in STRICT_TO_NORMAL:
                    part = part.replace(old.encode(), new.encode())
                part = part.replace(b' w:conformance="strict"', b"")
                if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                    part = strict_values_to_transitional(part.decode("utf8")).encode("utf8")
            z.writestr(item, part)
    return out.getvalue()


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


def read_docx(data):
    try:
        data = normalize_docx(data)
        z = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        st.error("This file is not a real .docx Word document (it may be an old .doc file renamed to .docx). "
                 "Open it in Word, choose File > Save As > Word Document (.docx), and upload it again, "
                 "or upload a PDF instead.")
        st.stop()
    images = docx_images_in_order(z)
    text = None
    try:  # Pandoc keeps Word equation-editor equations as LaTeX math, plus tables and headings
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "paper.docx")
            with open(src, "wb") as f:
                f.write(data)
            text = pypandoc.convert_file(src, "latex", extra_args=["--wrap=none"])
    except Exception:
        text = None
    if text and text.strip():
        return place_docx_figures(text, z)
    images = [(b, e) for b, e in images if e in MIME and is_real_figure(b)]
    try:
        d = docx.Document(io.BytesIO(data))
        text = "\n".join(p.text for p in d.paragraphs)
        for t in d.tables:
            text += "\n[TABLE]\n" + "\n".join(" | ".join(c.text for c in row.cells) for row in t.rows)
    except Exception:
        doc = z.read("word/document.xml").decode("utf8", "ignore")
        text = "\n".join("".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))
                         for p in re.findall(r"<w:p[ >].*?</w:p>", doc, re.S))
    return text, images


FIG_MARK = "FIGFILE{}"   # where each figure image sits in the text; replaced by its file name (fig1.png ...)
MIN_FIGURE_PX = 300      # logos, QR codes, licence badges and icons are smaller than this on both sides


def is_real_figure(data):
    """Logos, QR codes, licence badges, icons and blank images are not figures of the paper."""
    try:
        img = Image.open(io.BytesIO(data))
        w, h = img.size
    except Exception:
        return False
    return max(w, h) >= MIN_FIGURE_PX and min(w, h) >= 40


def place_docx_figures(text, z):
    """Keep every figure image at its own place in the text, next to its own caption, so Gemini cannot
    give a caption the wrong picture. Images before the abstract (title-page logos) and small images
    (logos, QR codes, badges, icons) are left out."""
    abstract = re.search(r"\\begin\{abstract\}|abstract", text, re.I)
    images, seen = [], {}

    def repl(m):
        path = "word/" + m.group(1).lstrip("/").replace("word/", "", 1)
        ext = path.rsplit(".", 1)[-1].lower()
        if abstract and m.start() < abstract.start():
            return ""  # title block: university and conference logos
        try:
            data = z.read(path)
        except KeyError:
            return ""
        if not is_real_figure(data):
            return ""
        if ext not in MIME:
            return f"\n% MISSING: a figure image here is in {ext.upper()} format; please supply it as PNG or JPEG\n"
        if path not in seen:
            images.append((data, ext))
            seen[path] = len(images)
        return "\\includegraphics{" + FIG_MARK.format(seen[path]) + "}"
    text = re.sub(r"\\includegraphics(?:\[[^\]]*\])?\{([^}]*)\}", repl, text)
    return text, images


def read_pdf(data):
    """Text with a marker where each figure is, plus the figure images (logos and repeated header images
    left out)."""
    pdf = fitz.open(stream=data, filetype="pdf")
    counts = {}
    for page in pdf:  # an image on several pages is a header logo, not a figure
        for img in page.get_images(full=True):
            counts[img[0]] = counts.get(img[0], 0) + 1
    images, seen, pages = [], {}, []
    for page in pdf:
        items = [(b[1], b[0], b[4]) for b in page.get_text("blocks") if b[6] == 0]
        try:
            infos = page.get_image_info(xrefs=True)
        except Exception:
            infos = []
        for info in infos:
            xref = info.get("xref")
            if not xref or counts.get(xref, 0) > 1 and len(pdf) > 1:
                continue
            try:
                ex = pdf.extract_image(xref)
            except Exception:
                continue
            ext = ex["ext"].lower()
            if ext not in MIME or not is_real_figure(ex["image"]):
                continue
            if xref not in seen:
                images.append((ex["image"], ext))
                seen[xref] = len(images)
            x0, y0 = info["bbox"][0], info["bbox"][1]
            items.append((y0, x0, "\\includegraphics{" + FIG_MARK.format(seen[xref]) + "}\n"))
        half = page.rect.width / 2
        # reading order: left column top to bottom, then right column (full-width items by their position)
        items.sort(key=lambda t: (0 if t[1] < half else 1, t[0]))
        pages.append("".join(t[2] if t[2].endswith("\n") else t[2] + "\n" for t in items))
    return "\n".join(pages), images


# =============================================================================================
# 4. Figures: sharpen blurry ones, enlarge small ones, light copies for Gemini
# =============================================================================================
MIME = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}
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


MAX_FIG_PX = 2400   # 7 in (two columns) at 300 dpi is 2100 px, so larger pictures only waste memory


def normalize_figure(data, ext):
    """Figures taken out of a PDF can be huge or in odd colour modes (CMYK, palette). Make them ordinary RGB
    pictures of a sensible size, so LaTeX, Word and the server's memory all cope."""
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
        if img.mode in ("RGB", "L") and max(img.size) <= MAX_FIG_PX:
            return data, ext
        img = open_rgb(data)
        if max(img.size) > MAX_FIG_PX:
            scale = MAX_FIG_PX / max(img.size)
            img = img.resize((max(1, round(img.size[0] * scale)), max(1, round(img.size[1] * scale))), Image.LANCZOS)
        out = io.BytesIO()
        if ext == "png":
            img.save(out, "PNG", optimize=True)
        else:
            img.save(out, "JPEG", quality=92)
        return out.getvalue(), ext
    except Exception:
        return data, ext


def crop_margins(data, ext, number):
    """Remove the empty (white or transparent) margins around a figure's content, so the picture is centred in
    its column and no blank space is left above, below or beside it. Tiny specks far from the content are
    ignored. Returns (bytes, ext, note)."""
    if np is None:
        return data, ext, None
    try:
        img = open_rgb(data)
        w, h = img.size
        dark = np.asarray(img).min(axis=2) < 233  # same as 'darker than 22/255', without big temporary copies
        B = 8  # work on 8x8-pixel blocks: connect pieces of the drawing that are close together
        bh, bw = -(-h // B), -(-w // B)
        pad = np.pad(dark, ((0, bh * B - h), (0, bw * B - w)))
        count = pad.reshape(bh, B, bw, B).sum(axis=(1, 3))
        grid = count > 0
        seen = np.zeros_like(grid)
        keep = []
        for y0, x0 in np.argwhere(grid):
            if seen[y0, x0]:
                continue
            stack, comp = [(y0, x0)], []
            seen[y0, x0] = True
            while stack:
                y, x = stack.pop()
                comp.append((y, x))
                for dy in (-2, -1, 0, 1, 2):
                    for dx in (-2, -1, 0, 1, 2):
                        yy, xx = y + dy, x + dx
                        if 0 <= yy < bh and 0 <= xx < bw and grid[yy, xx] and not seen[yy, xx]:
                            seen[yy, xx] = True
                            stack.append((yy, xx))
            if sum(count[y, x] for y, x in comp) >= 60:  # real content, not a speck
                keep += comp
        if not keep:
            return data, ext, None
        ys, xs = zip(*keep)
        m = 10
        box = (max(min(xs) * B - m, 0), max(min(ys) * B - m, 0), min((max(xs) + 1) * B + m, w), min((max(ys) + 1) * B + m, h))
        if (box[2] - box[0]) * (box[3] - box[1]) > 0.93 * w * h:  # hardly any margin: leave it alone
            return data, ext, None
        out = io.BytesIO()
        cropped = img.crop(box)
        if ext == "png":
            cropped.save(out, "PNG", optimize=True)
        else:
            cropped.save(out, "JPEG", quality=95)
        return out.getvalue(), ext, f"Fig. {number}: the empty space around the picture was removed so it sits centred."
    except Exception:
        return data, ext, None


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


# =============================================================================================
# 5. LaTeX helpers
# =============================================================================================
def find_group(text, start):
    """Return (content, end) of the {...} group starting at text[start] == '{'."""
    depth = 0
    for i in range(start, len(text)):
        if text[i] == "{" and (i == 0 or text[i - 1] != "\\"):
            depth += 1
        elif text[i] == "}" and (i == 0 or text[i - 1] != "\\"):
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


def split_doc(latex):
    """(preamble, body between \\begin{document} and \\end{document}, tail after it)."""
    a = latex.find("\\begin{document}")
    b = latex.rfind("\\end{document}")
    if a < 0:
        return "", latex, ""
    if b < 0:
        b = len(latex)
    return latex[:a], latex[a + len("\\begin{document}"):b], latex[b + len("\\end{document}"):]


def join_doc(pre, body, tail):
    return pre + "\\begin{document}" + body + "\\end{document}" + tail


# =============================================================================================
# 6. Fixing Gemini's LaTeX so it matches the official template exactly
# =============================================================================================
TEMPLATE_PACKAGES = ["cite", "amsmath", "amssymb", "amsfonts", "algorithmic", "graphicx", "textcomp", "xcolor"]
ALLOWED_PACKAGES = {"multirow", "booktabs", "algorithm", "array", "url", "bm", "siunitx", "makecell",
                    "tabularx", "subfig", "balance", "adjustbox", "rotating", "mathtools", "upgreek"}


def clean_output(answer):
    """Remove code fences and anything around the LaTeX document."""
    t = answer.replace("```latex", "").replace("```tex", "").replace("```", "")
    start = t.find("\\documentclass")
    if start > 0:
        t = t[start:]
    return t.strip() + "\n"


def enforce_preamble(latex, paper):
    """Use the official template preamble; keep only safe extra packages and the author's own macros."""
    pre, body, tail = split_doc(latex)
    keep, extra = [], []
    lines = pre.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i]
        s = line.strip()
        i += 1
        if not s or s.startswith("%") or s.startswith("\\documentclass") or s.startswith("\\IEEEoverride"):
            continue
        m = re.match(r"\\usepackage(\[[^\]]*\])?\{([^}]*)\}", s)
        if m:
            for pkg in [p.strip() for p in m.group(2).split(",")]:
                if pkg in ALLOWED_PACKAGES and pkg not in extra:
                    extra.append(pkg)
            continue
        if re.match(r"\\(newcommand|renewcommand|DeclareMathOperator|providecommand|def\\|newtheorem)", s):
            block = [line]  # a definition can run over several lines: keep it whole (balanced braces)
            depth = s.count("{") - s.count("}")
            while depth > 0 and i < len(lines):
                block.append(lines[i])
                depth += lines[i].count("{") - lines[i].count("}")
                i += 1
            keep.append("\n".join(block))
    option = "conference,a4paper" if paper == "a4" else "conference"
    head = [f"\\documentclass[{option}]{{IEEEtran}}", "\\IEEEoverridecommandlockouts",
            "% Template version as of 6/27/2024 (IEEE-conference-template-062824)",
            "\\usepackage{cite}", "\\usepackage{amsmath,amssymb,amsfonts}", "\\usepackage{algorithmic}",
            "\\usepackage{graphicx}", "\\usepackage{textcomp}", "\\usepackage{xcolor}"]
    head += [f"\\usepackage{{{p}}}" for p in extra]
    head += keep
    # layout commands are never allowed in the body either
    body = re.sub(r"\\(newpage|clearpage|pagestyle\{[^}]*\}|thispagestyle\{[^}]*\})", "", body)
    return join_doc("\n".join(head) + "\n", body, tail)


def add_package(latex, pkg):
    pre, body, tail = split_doc(latex)
    if re.search(r"\\usepackage(\[[^\]]*\])?\{[^}]*\b" + re.escape(pkg) + r"\b", pre):
        return latex
    return join_doc(pre + f"\\usepackage{{{pkg}}}\n", body, tail)


def remove_template_text(latex):
    """Drop leftover guidance text from the IEEE template, if Gemini copied any."""
    pre, body, tail = split_doc(latex)
    body = re.sub(r"\{\\footnotesize\s*\\textsuperscript\{\*\}Note:.*?\}", "", body, flags=re.S)
    body = re.sub(r"\\thanks\{Identify applicable funding agency here\.[^}]*\}", "", body)
    body = re.sub(r"\\color\{red\}.*?(?=\\end\{document\}|$)", "", body, flags=re.S)
    return join_doc(pre, body, tail)


def remove_empty_sections(latex):
    """An unnumbered section with no text (e.g., an empty Acknowledgment) is removed."""
    pre, body, tail = split_doc(latex)
    body = re.sub(r"\\section\*\{[^}]*\}\s*(?=\\section|\\begin\{thebibliography\}|\\bibliography|%\s*References formatted|$)",
                  "", body)
    return join_doc(pre, body, tail)


def join_definitions(items):
    items = [re.sub(r"[.;,]\s*$", "", i.strip()) for i in items if i.strip()]
    items = [i[0].lower() + i[1:] if i and i[0].isupper() and not i[:2].isupper() else i for i in items]
    if not items:
        return ""
    if len(items) == 1:
        return items[0]
    return ", ".join(items[:-1]) + ", and " + items[-1]


def fix_where_lists(latex):
    """IEEE defines symbols in one running sentence ("where x is ..., and y is ..."), never as bullets.
    A bullet that is itself an equation ("U = ...") becomes a numbered display equation."""
    count = [0]

    def repl(m):
        lead, items_src = m.group(1), m.group(2)
        items = [i for i in re.split(r"\\item\b", items_src)[1:]]
        eq_items, defs = [], []
        for it in items:
            s = it.strip()
            if re.fullmatch(r"\$[^$]*[=<>\\][^$]*\$\s*[.,;]?", s) and re.search(r"=|\\leq|\\geq|<|>", s):
                eq_items.append(s.strip(" .,;").strip("$"))
            else:
                defs.append(s)
        count[0] += 1
        lead = lead.rstrip().rstrip(":").rstrip()
        out = ""
        if eq_items:
            if re.fullmatch(r"where", lead.strip(), re.I):
                lead = "where"
            out += lead + "\n"
            for k, e in enumerate(eq_items):
                punct = "," if (defs or k < len(eq_items) - 1) else "."
                out += "\\begin{equation}\n" + e + punct + "\n\\end{equation}\n"
            if defs:
                out += "where " + join_definitions(defs) + ".\n"
        else:
            if re.search(r"where\s*$", lead, re.I):
                out += lead + " " + join_definitions(defs) + ".\n"
            else:
                out += lead + " " + join_definitions(defs) + ".\n"
        return out

    pre, body, tail = split_doc(latex)
    body = re.sub(r"((?:^|\n)[^\n]*?\bwhere\b[^\n]{0,120}?):\s*\n\s*\\begin\{itemize\}(.*?)\\end\{itemize\}",
                  repl, body, flags=re.S | re.I)
    return join_doc(pre, body, tail), count[0]


def fix_equations(latex):
    """IEEE numbers every displayed equation. Unnumbered displays become numbered; an align block whose
    lines are separate equations becomes one equation per line (so PDF and Word numbers match)."""
    pre, body, tail = split_doc(latex)
    changed = [0]

    def numbered(inner):
        changed[0] += 1
        return "\\begin{equation}\n" + inner.strip() + "\n\\end{equation}"
    body = re.sub(r"\\\[(.*?)\\\]", lambda m: numbered(m.group(1)), body, flags=re.S)
    body = re.sub(r"\$\$(.*?)\$\$", lambda m: numbered(m.group(1)), body, flags=re.S)
    body = re.sub(r"\\begin\{equation\*\}(.*?)\\end\{equation\*\}", lambda m: numbered(m.group(1)), body, flags=re.S)
    body = re.sub(r"\\begin\{eqnarray\*?\}", r"\\begin{align}", body)
    body = re.sub(r"\\end\{eqnarray\*?\}", r"\\end{align}", body)

    def split_align(m):
        inner = m.group(2)
        if "\\nonumber" in inner or "\\notag" in inner or "\\begin{" in inner:
            return "\\begin{align}" + inner + "\\end{align}"
        lines = [l for l in re.split(r"\\\\(?:\[[^\]]*\])?", inner) if l.strip()]
        if m.group(1) == "*":
            changed[0] += 1
        return "\n".join("\\begin{equation}\n" + l.replace("&", "").strip() + "\n\\end{equation}" for l in lines)
    body = re.sub(r"\\begin\{align(\*?)\}(.*?)\\end\{align\*?\}", split_align, body, flags=re.S)
    return join_doc(pre, body, tail), changed[0]


def labels_of(body, env_pattern):
    out = []
    for m in re.finditer(r"\\begin\{(" + env_pattern + r")\}(.*?)\\end\{\1\}", body, re.S):
        out += re.findall(r"\\label\{([^}]*)\}", m.group(2))
    return out


def fix_cross_references(latex):
    """IEEE: equations cited as (1) via \\eqref, "Equation (1)" only at a sentence start;
    figures always "Fig. 1"; tables "Table I"."""
    pre, body, tail = split_doc(latex)
    for lab in labels_of(body, "equation|align"):
        L = re.escape(lab)
        ref = r"\\(?:eq)?ref\{" + L + r"\}"
        # "Eq. (1)", "Eq.~\eqref{}", "equation (1)" ...
        body = re.sub(r"(^|[.!?]\s+|\n\s*)(?:Eqs?\.|Eqn\.|Equation|equation)\s*~?\s*\(?\s*" + ref + r"(?:\s*\))?",
                      lambda m: m.group(1) + "EQSTARTMARK\\eqref{" + lab + "}", body)
        body = re.sub(r"(?:Eqs?\.|Eqn\.|Equation|equation)\s*~?\s*\(?\s*" + ref + r"(?:\s*\))?",
                      lambda m: "\\eqref{" + lab + "}", body)
        body = re.sub(r"\(\s*\\ref\{" + L + r"\}\s*\)", lambda m: "\\eqref{" + lab + "}", body)
        body = re.sub(r"(?<!eq)\\ref\{" + L + r"\}", lambda m: "\\eqref{" + lab + "}", body)
    body = body.replace("EQSTARTMARK", "Equation ")
    for lab in labels_of(body, r"figure\*?"):
        body = re.sub(r"\b(?:Figure|figure|Fig|fig\.?)\s*~?\s*\\ref\{" + re.escape(lab) + r"\}",
                      "Fig.~\\\\ref{" + lab + "}", body)
    return join_doc(pre, body, tail)


def fix_references(latex):
    """Reference list in order of first citation; ", et al." -> " et al."."""
    pre, body, tail = split_doc(latex)
    m = re.search(r"(\\begin\{thebibliography\}\{[^}]*\})(.*?)(\\end\{thebibliography\})", body, re.S)
    if not m:
        return latex
    items_src = m.group(2).replace(", et al.", " et al.").replace(",et al.", " et al.")
    parts = re.split(r"(?=\\bibitem)", items_src)
    head, items = parts[0], [p for p in parts[1:] if p.strip()]

    def key_of(it):
        k = re.match(r"\\bibitem(?:\[[^\]]*\])?\{([^}]*)\}", it)
        return k.group(1).strip() if k else ""
    order = []
    for group in re.findall(r"\\cite\{([^}]*)\}", body[:m.start()]):
        for k in group.split(","):
            k = k.strip()
            if k and k not in order:
                order.append(k)
    rank = {k: i for i, k in enumerate(order)}
    items.sort(key=lambda it: rank.get(key_of(it), len(order)))
    items = [it.rstrip() + "\n" for it in items]
    body = body[:m.start()] + m.group(1) + head + "".join(items) + m.group(3) + body[m.end():]
    return join_doc(pre, body, tail)


# ---------- Tables: the template style, sized to fit ----------
COL_CHARS = 66     # about how many 8 pt characters fit across one IEEE column (3.5 in)
PAGE_CHARS = 136   # across both columns (7.16 in)
WRAP_CHARS = 22    # a wrapped text column needs at least about this many characters
NUMERIC = re.compile(r"^[\s\d.,%±+\-–—()/:x×eE~$\\]*$")


def tabular_cells(tabular):
    m = re.search(r"\\begin\{tabular\}\{((?:[^{}]|\{[^{}]*\})*)\}", tabular)
    if not m:
        return None
    body = tabular[m.end():tabular.rfind("\\end{tabular}")]
    clean = re.sub(r"\\(hline|toprule|midrule|bottomrule)|\\cline\{[^}]*\}", "", body)
    rows = [r for r in re.split(r"\\\\(?:\[[^\]]*\])?", clean) if r.strip()]
    cells = []
    for r in rows:
        row = []
        for c in r.split("&"):
            span = re.match(r"\s*\\multicolumn\{(\d+)\}", c)
            text = re.sub(r"\\multicolumn\{\d+\}\{[^}]*\}", "", c)
            text = re.sub(r"\\[a-zA-Z]+\*?|[{}$\\]", "", text.replace("---", "-").replace("--", "-")).strip()
            if span and int(span.group(1)) > 1:  # a cell spanning columns does not set one column's width
                row += [""] * int(span.group(1))
            else:
                row.append(text)
        cells.append(row)
    kinds = re.findall(r"[lcrX]|[pmb]\{[^}]*\}", re.sub(r"[@!<>]\{[^}]*\}|\|", "", m.group(1)))
    ncols = max([len(kinds)] + [len(r) for r in cells])
    return m, kinds, cells, ncols


def column_profile(cells, ncols):
    widest, texty = [0] * ncols, [False] * ncols
    for r in cells:
        for i, c in enumerate(r[:ncols]):
            widest[i] = max(widest[i], len(c))
            if c and not NUMERIC.match(c) and len(c) > 12:
                texty[i] = True
    return widest, texty


CHAR_PT = 4.0        # average width of an 8 pt Times character
CELL_PAD_PT = 12.0   # \tabcolsep on both sides of a column
WIDTH_PT = {"column": 252.0, "page": 516.0, "landscape": 660.0}  # IEEEtran conference text block


def column_needs(cells, ncols, wrap=None):
    """Per column: (natural width, smallest sensible width when wrapping), in characters."""
    natural, smallest = [1] * ncols, [1] * ncols
    widest, texty = column_profile(cells[1:] or cells, ncols)  # a long header does not make numbers "text"
    for ri, row in enumerate(cells):
        for i, c in enumerate(row[:ncols]):
            factor = 1.12 if ri == 0 else 1.0  # bold header text is wider
            natural[i] = max(natural[i], len(c) * factor)
            longest_word = max([len(w) for w in c.split()] or [0]) * factor
            smallest[i] = max(smallest[i], longest_word)
    for i in range(ncols):
        if texty[i]:
            smallest[i] = max(smallest[i], min(natural[i], wrap or WRAP_CHARS))
        else:  # numbers never wrap; only their header may
            body = max([len(r[i]) for r in cells[1:] if i < len(r)] or [0])
            smallest[i] = max(smallest[i], body)
    return natural, smallest


def fits(widths, ncols, width_pt):
    return sum(w * CHAR_PT for w in widths) + CELL_PAD_PT * ncols <= width_pt


def wrapped_spec(cells, ncols, width_pt, wrap=None):
    """p{} columns that share the width, so long cells wrap instead of the table shrinking:
    every table keeps IEEE's 8 pt text."""
    natural, smallest = column_needs(cells, ncols, wrap)
    widest, texty = column_profile(cells[1:] or cells, ncols)
    avail = width_pt - CELL_PAD_PT * ncols - 0.4 * (ncols + 1) - 3  # padding, rule widths, a little slack
    w = [s * CHAR_PT for s in smallest]
    extra = avail - sum(w)
    want = [max(0.0, (natural[i] - smallest[i]) * CHAR_PT) for i in range(ncols)]
    if extra > 0 and sum(want) > 0:
        for i in range(ncols):
            w[i] += min(want[i], extra * want[i] / sum(want))
    spec = []
    for i in range(ncols):
        align = "\\raggedright" if texty[i] else "\\centering"
        spec.append(">{" + align + "\\arraybackslash}p{" + f"{w[i]:.1f}pt" + "}")
    return "|" + "|".join(spec) + "|"


def plain_spec(kinds, ncols):
    spec = [k if k in "lcr" else ("l" if i == 0 else "c") for i, k in
            enumerate(kinds + ["c"] * (ncols - len(kinds)))]
    return "|" + "|".join(spec[:ncols]) + "|"


def template_rules(tabular):
    """If the table has no rules at all, give it the template's grid; make the header row bold."""
    head = re.match(r"(\\begin\{tabular\}\{(?:[^{}]|\{[^{}]*\})*\})", tabular)
    body = tabular[head.end():tabular.rfind("\\end{tabular}")]
    if not re.search(r"\\(hline|cline|toprule|midrule|bottomrule)", body):
        rows = [r.strip() for r in re.split(r"\\\\(?:\[[^\]]*\])?", body) if r.strip()]
        body = "\n\\hline\n" + "\n".join(r + " \\\\\n\\hline" for r in rows) + "\n"
    # bold header row, when it is plain text
    rows = re.split(r"(\\\\)", body, maxsplit=1)
    first = rows[0]
    if "\\textbf" not in first and "\\multicolumn" not in first and "&" in first:
        cells = first.split("&")
        lead = re.match(r"\s*(\\hline\s*)?", cells[0]).group(0)
        cells[0] = cells[0][len(lead):]
        cells = [("\\textbf{" + c.strip() + "}") if c.strip() else c for c in cells]
        rows[0] = lead + " & ".join(cells) + " "
        body = "".join(rows)
    return head.group(1) + body + "\\end{tabular}"


def fix_tables(latex):
    """IEEE template rules for tables: caption (table head) above, label after the caption, 8 pt text,
    the template's grid, placed at the top of a column. Width:
      - fits one column  -> table
      - wider            -> table* across both columns, text columns wrap
      - very wide        -> still table*, upright, with narrower columns (a table is never turned sideways)
    Rows are opened up with \\arraystretch 1.3 (IEEEtran_HOWTO). A final safety box guarantees
    nothing can run into the other column."""
    used = set()

    def place(m):
        env, body = m.group(1), m.group(3)
        tab = re.search(r"\\begin\{tabular\}.*?\\end\{tabular\}", body, re.S)
        parsed = tabular_cells(tab.group(0)) if tab else None
        if not parsed:
            return m.group(0)
        spec_m, kinds, cells, ncols = parsed
        natural, smallest = column_needs(cells, ncols)
        # IEEE: one column if it fits; otherwise across both columns; landscape page only if still too wide.
        # Long cells wrap; the 8 pt text is never shrunk.
        choice = None
        levels = ([("column", "table", r"\columnwidth")] if not env.endswith("*") and ncols <= 6 else []) + \
                 [("page", "table*", r"\textwidth")]
        for level, new_env, limit in levels:
            if fits(natural, ncols, WIDTH_PT[level]):
                choice = (new_env, limit, plain_spec(kinds, ncols))
                break
            if fits(smallest, ncols, WIDTH_PT[level]):
                choice = (new_env, limit, wrapped_spec(cells, ncols, WIDTH_PT[level]))
                break
        if choice is None:  # very wide: still across both columns, upright, with narrower wrapped columns
            choice = ("table*", r"\textwidth", wrapped_spec(cells, ncols, WIDTH_PT["page"], wrap=8))
        new_env, limit, spec = choice
        if new_env.startswith("sideways"):
            used.add("rotating")
        tabular = tab.group(0)
        tabular = tabular[:spec_m.start(1)] + spec + tabular[spec_m.end(1):]
        tabular = template_rules(tabular)
        used.update({"array", "adjustbox"})
        rest = body.replace(tab.group(0), "")
        cap = re.search(r"\\caption\{", rest)
        caption = ""
        if cap:
            c_text, c_end = find_group(rest, cap.end() - 1)
            caption = "\\caption{" + c_text.strip().rstrip(".") + "}"
            rest = rest[:cap.start()] + rest[c_end:]
        lab = re.search(r"\\label\{[^}]*\}", rest)
        label = lab.group(0) if lab else ""
        notes = re.sub(r"\\label\{[^}]*\}|\\centering|\\begin\{center\}|\\end\{center\}|"
                       r"\\(footnotesize|small|scriptsize|tiny|normalsize)\b|\\(begin|end)\{adjustbox\}(\{[^}]*\})?",
                       "", rest).strip()
        inner = ("\n\\renewcommand{\\arraystretch}{1.3}\n" + caption + label + "\n\\centering\n\\footnotesize\n"
                 "\\begin{adjustbox}{max width=" + limit + "}\n" + tabular + "\n\\end{adjustbox}\n"
                 + (notes + "\n" if notes else ""))
        opt = "" if new_env.startswith("sideways") else "[!t]"
        return "\\begin{" + new_env + "}" + opt + inner + "\\end{" + new_env + "}"

    latex = re.sub(r"\\begin\{(table\*?|sidewaystable\*?)\}(\[[^\]]*\])?(.*?)\\end\{\1\}", place, latex, flags=re.S)
    for pkg in ("array", "adjustbox", "rotating"):
        if pkg in used:
            latex = add_package(latex, pkg)
    return latex


WIDE_ASPECT = 2.6      # an image this much wider than tall would be too small in one column
MIN_FIG_TEXT_PT = 3.5  # letters smaller than this (stem height) in one column are hard to read -> both columns


def figure_text_px(data):
    """Typical height in pixels of the letters inside a figure (None if it has little text). Measured from the
    vertical strokes of dark letters, which are about the height of the small letters."""
    if np is None:
        return None
    try:
        img = Image.open(io.BytesIO(data)).convert("L")
        dark = np.asarray(img) < 110
        h = dark.shape[0]
        edges = np.diff(np.pad(dark, ((1, 1), (0, 0))).astype(np.int8), axis=0)
        starts, ends = np.argwhere(edges == 1), np.argwhere(edges == -1)
        starts = starts[np.lexsort((starts[:, 0], starts[:, 1]))]
        ends = ends[np.lexsort((ends[:, 0], ends[:, 1]))]
        runs = ends[:, 0] - starts[:, 0]
        letters = runs[(runs >= 4) & (runs <= max(8, 0.08 * h))]
        return float(np.percentile(letters, 80)) if len(letters) >= 150 else None
    except Exception:
        return None


def fix_figures(latex, fig_sizes=None):
    """Template figure layout: [!t] placement, centred, label after caption. A figure sits in one column at full
    column width (a very tall one is scaled to fit the column with its caption). It spans both columns when it
    would be too small to read in one column: a very wide image, or one whose letters would print below
    MIN_FIG_TEXT_PT."""
    fig_sizes = fig_sizes or {}

    def place(m):
        env, body = m.group(1), m.group(3)
        body = re.sub(r"\\centerline\{(\\includegraphics(\[[^\]]*\])?\{[^}]*\})\}", r"\\centering\n\1", body)
        files = re.findall(r"\\includegraphics(?:\[[^\]]*\])?\{([^}]*)\}", body)
        aspects = [fig_sizes[f][0] / fig_sizes[f][1] for f in files if f in fig_sizes and fig_sizes[f][1]]
        # size the letters would have at one-column width (252 pt); too small -> across both columns (516 pt)
        text_pt = [fig_sizes[f][2] * 252.0 / fig_sizes[f][0] for f in files
                   if f in fig_sizes and len(fig_sizes[f]) > 2 and fig_sizes[f][2] and fig_sizes[f][0]]
        if aspects:
            small_text = bool(text_pt) and min(text_pt) < MIN_FIG_TEXT_PT
            env = "figure*" if max(aspects) >= WIDE_ASPECT or small_text else "figure"
        n = max(1, len(files))
        width = r"\textwidth" if env.endswith("*") else r"\columnwidth"
        height = (0.6 if env.endswith("*") else 0.75) / n  # leaves room for the caption on the same page
        opts = f"width={width},height={height:.2f}\\textheight,keepaspectratio"
        body = re.sub(r"\\includegraphics(\[[^\]]*\])?\{", lambda g: "\\includegraphics[" + opts + "]{", body)
        if "\\centering" not in body:
            body = "\n\\centering" + body
        cap = re.search(r"\\caption\{", body)
        if cap:  # IEEE figure captions end with a full stop
            c_text, c_end = find_group(body, cap.end() - 1)
            if c_text.strip() and not c_text.strip().endswith((".", "?", "!")):
                body = body[:cap.start()] + "\\caption{" + c_text.strip() + ".}" + body[c_end:]
        cap = re.search(r"\\caption\{", body)
        lab = re.search(r"\\label\{[^}]*\}", body)
        if cap and lab and lab.start() < cap.start():  # IEEE: label must follow the caption
            label = lab.group(0)
            body = body.replace(label, "", 1)
            cap = re.search(r"\\caption\{", body)
            c_text, c_end = find_group(body, cap.end() - 1)
            body = body[:c_end] + label + body[c_end:]
        return "\\begin{" + env + "}[!t]" + body + "\\end{" + env + "}"
    return re.sub(r"\\begin\{(figure\*?)\}(\[[^\]]*\])?(.*?)\\end\{\1\}", place, latex, flags=re.S)


def place_floats_before_references(latex):
    """No figure or table may sit among the references: move any that Gemini put after the reference list to the end
    of the text, and make LaTeX place every waiting float before the references start."""
    pre, body, tail = split_doc(latex)
    m = re.search(r"\\bibliographystyle|\\begin\{thebibliography\}|\\bibliography\{", body)
    if not m:
        return latex
    head, refs = body[:m.start()], body[m.start():]
    pat = r"\\begin\{(figure\*?|table\*?)\}.*?\\end\{\1\}[ \t]*\n?"
    moved = [x.group(0) for x in re.finditer(pat, refs, re.S)]
    refs = re.sub(pat, "", refs, flags=re.S)
    if moved:
        ack = re.search(r"\\section\*\{\s*Acknowledg[^}]*\}", head)
        at = ack.start() if ack and ack.start() > len(head) * 0.5 else len(head)
        head = head[:at].rstrip() + "\n\n" + "\n".join(x.strip() for x in moved) + "\n\n" + head[at:]
    if "\\FloatBarrier" not in head:
        head = head.rstrip() + "\n\n\\FloatBarrier\n"
    if "{placeins}" not in pre:
        pre = pre.rstrip("\n") + "\n\\usepackage{placeins}\n"
    return join_doc(pre, head + refs, tail)


# =============================================================================================
# 7. IEEE check: figures, tables, equations, references, numbering, structure
# =============================================================================================
METHOD_WORDS = r"architecture|method|methodology|proposed|model|framework|algorithm|design|approach|system"


def check_paper(latex, unnumbered_fixed=0, where_fixed=0):
    """Returns a list of (kind, number, message). kind: fig, tab, eq, ref, gen."""
    issues = []
    pre, body, tail = split_doc(latex)
    body = re.sub(r"\\verb(.)(.*?)\1", " ", body)  # example code shown verbatim is not real text
    floats = r"figure\*?|table\*?|sidewaystable\*?|equation|align"
    text_only = re.sub(r"\\begin\{(" + floats + r")\}.*?\\end\{\1\}", " ", body, flags=re.S)
    text_only = re.sub(r"\\begin\{thebibliography\}.*?\\end\{thebibliography\}", " ", text_only, flags=re.S)

    labels = re.findall(r"\\label\{([^}]*)\}", body)
    for lab in sorted({l for l in labels if labels.count(l) > 1}):
        issues.append(("gen", 0, f"The label \"{lab}\" is used twice, so one cross-reference points to the wrong item."))
    for lab in sorted(set(re.findall(r"\\(?:eq|auto|c)?ref\{([^}]*)\}", body)) - set(labels)):
        issues.append(("gen", 0, f"The text refers to \"{lab}\", which does not exist, so it would print as \"??\"."))

    # Figures and tables: caption, label, cited before they appear, cited in order
    first_cites = {"fig": [], "tab": []}
    fig = tab = 0
    for m in re.finditer(r"\\begin\{(figure\*?|table\*?|sidewaystable\*?)\}(.*?)\\end\{\1\}", body, re.S):
        is_fig = m.group(1).startswith("figure")
        if is_fig:
            fig += 1
            kind, num, name, what = "fig", fig, f"Fig. {fig}", "figure"
        else:
            tab += 1
            kind, num, name, what = "tab", tab, f"Table {roman(tab)}", "table"
        if "\\caption" not in m.group(2):
            issues.append((kind, num, f"{name} has no caption. IEEE requires a caption for every {what}."))
        lab = re.search(r"\\label\{([^}]*)\}", m.group(2))
        if not lab:
            issues.append((kind, num, f"{name} has no label, so the text cannot cite it. Cite it in the text "
                                      f"before it appears."))
            continue
        pos = [r.start() for r in re.finditer(r"\\(?:auto|c)?ref\{" + re.escape(lab.group(1)) + r"\}", body)
               if not (m.start() <= r.start() < m.end())]
        if not pos:
            issues.append((kind, num, f"{name} is never cited in the text. IEEE requires every {what} to be "
                                      f"cited in the text before it appears."))
        else:
            first_cites[kind].append((min(pos), num, name))
            if min(pos) > m.start():
                issues.append((kind, num, f"{name} is first cited after it appears. IEEE: insert {what}s after "
                                          f"they are cited in the text."))
    for kind, label in (("fig", "Figures"), ("tab", "Tables")):
        ordered = sorted(first_cites[kind])
        if [n for _, n, _ in ordered] != sorted(n for _, n, _ in ordered):
            issues.append(("gen", 0, f"{label} are first cited out of order "
                                     f"({', '.join(nm for _, _, nm in ordered)}). IEEE numbers them in the "
                                     f"order they are first cited."))

    # Equations
    eq = 0
    for m in re.finditer(r"\\begin\{(equation|align)\}(.*?)\\end\{\1\}", body, re.S):
        eq += 1
        inner = re.sub(r"\\label\{[^}]*\}", "", m.group(2))
        if not re.search(r"\\label\{", m.group(2)):
            pass
        after = body[m.end():m.end() + 250].lstrip().lower()
        before = body[max(0, m.start() - 250):m.start()].lower()
        symbols = re.findall(r"(?<![\\a-zA-Z])[a-zA-Z](?![a-zA-Z])", re.sub(r"\\[a-zA-Z]+", "", inner))
        shared = after.startswith("\\begin{equation") or after.startswith("\\begin{align")
        if symbols and not shared and not re.match(r"(where|in which|here)\b", after) and "where" not in before:
            issues.append(("eq", eq, f"Equation ({eq}): make sure every symbol is defined just before or after "
                                     f"it (IEEE: \"where x is ...\")."))
    if unnumbered_fixed:
        issues.append(("gen", 0, f"{unnumbered_fixed} displayed equation(s) had no number; they are now "
                                 f"numbered, as IEEE requires (number equations consecutively)."))
    if where_fixed:
        issues.append(("gen", 0, f"{where_fixed} bulleted symbol list(s) after an equation were rewritten as one "
                                 f"\"where ...\" sentence, as IEEE requires. Please read them once."))
    for pat, msg in [
        (r"\b(?:Eqs?\.|Eqn\.)\s*~?\(?\s*\d+\)?|\bequation\s*~?\(\d+\)",
         "Equations are cited as \"(1)\", not \"Eq. (1)\" or \"equation (1)\", except at a sentence start."),
        (r"\bFigure\s*~?\d+|\bfig\.?\s*~?\d+|\bFig\s+\d+",
         "Figures are cited as \"Fig. 1\" in IEEE style, even at the beginning of a sentence."),
        (r"\bTable\s*~?\d+\b", "Tables are numbered with Roman numerals in IEEE style (\"Table I\")."),
        (r"\b(below|above|following|preceding) (figure|table|equation)\b",
         "Refer to figures, tables and equations by number, not as \"the figure below\"."),
        (r"\b(Ref\.|reference)\s*~?\\cite", "Refer simply to the reference number \"[3]\", not \"Ref. [3]\" or "
                                             "\"reference [3]\", except at the beginning of a sentence."),
    ]:
        hits = list(re.finditer(pat, text_only))
        if hits:
            issues.append(("gen", 0, f"{msg} Found {len(hits)} time(s), e.g. \"{hits[0].group(0).strip()}\"."))

    # Structure: method material inside Results
    secs = list(re.finditer(r"\\section\*?\{([^}]*)\}", body))
    for i, s in enumerate(secs):
        if re.search(r"result|discussion|evaluation|experiment", s.group(1), re.I):
            end = secs[i + 1].start() if i + 1 < len(secs) else len(body)
            for sub in re.findall(r"\\subsection\{([^}]*)\}", body[s.end():end]):
                if re.search(METHOD_WORDS, sub, re.I) and not re.search(r"setup|comparison|result|limitation", sub, re.I):
                    issues.append(("gen", 0, f"\"{sub}\" is under \"{s.group(1)}\" but looks like methodology. "
                                             f"Method material belongs in the Methodology section."))
    for i, s in enumerate(secs):
        end = secs[i + 1].start() if i + 1 < len(secs) else len(body)
        if not re.sub(r"\\label\{[^}]*\}|%.*", "", body[s.end():end]).strip():
            issues.append(("gen", 0, f"The section \"{s.group(1)}\" is empty."))
    subs = len(re.findall(r"\\subsection\{", body))
    if subs == 1:
        issues.append(("gen", 0, "There is only one subsection in a section. IEEE: if there are not at least two "
                                 "subtopics, do not introduce subheads."))

    # References
    keys = [k.strip() for k in re.findall(r"\\bibitem(?:\[[^\]]*\])?\{([^}]*)\}", body)]
    cited = []
    for group in re.findall(r"\\cite\{([^}]*)\}", body):
        for k in group.split(","):
            if k.strip() and k.strip() not in cited:
                cited.append(k.strip())
    for i, k in enumerate(keys):
        if k not in cited:
            issues.append(("ref", i + 1, f"Reference [{i + 1}] is never cited in the text. IEEE requires every "
                                         f"reference to be cited at least once."))
    for k in cited:
        if k not in keys and not k.startswith("IEEEexample:"):
            issues.append(("gen", 0, f"The text cites \"{k}\", but there is no matching reference (it would print "
                                     f"as [?])."))
    if not keys:
        issues.append(("gen", 0, "The paper has no reference list."))
    in_order = [k for k in cited if k in keys]
    if in_order and [k for k in keys if k in in_order] != in_order:
        issues.append(("gen", 0, "The reference list is not in the order the references are first cited. IEEE "
                                 "numbers references [1], [2], [3], ... in increasing order of first citation."))
    etal = [str(i + 1) for i, it in enumerate(re.split(r"\\bibitem", body)[1:]) if "et al." in it]
    if etal and "IEEEtran.bst" not in body:
        issues.append(("gen", 0, f"References [{'], ['.join(etal)}] use \"et al.\". The IEEE template asks for all "
                                 f"authors' names unless there are six authors or more."))
    if re.search(r"(?<!\\cite)\[\d+\]", text_only):
        issues.append(("gen", 0, "Some citations are typed as plain numbers like [3] instead of being linked to "
                                 "the reference list; check their numbering."))

    # Leftover template text and items Gemini could not fill in
    for phrase in ["dept. name of organization", "email address or ORCID", "Conference Paper Title",
                   "Identify applicable funding agency", "Given Name Surname"]:
        if phrase.lower() in body.lower():
            issues.append(("gen", 0, f"Template text \"{phrase}\" is still in the paper. IEEE: remove all template "
                                     f"text before submission."))
    for note in re.findall(r"%\s*MISSING:\s*(.+)", latex):
        issues.append(("gen", 0, f"Missing: {note.strip()}"))
    for note in re.findall(r"%\s*CHECK:\s*(.+)", latex):
        if "IEEE" not in note:
            issues.append(("gen", 0, f"Check: {note.strip()}"))
    return issues


def mark_issues_in_latex(latex, issues):
    """Put each problem as a % CHECK comment next to its item in the .tex file."""
    pre, body, tail = split_doc(latex)
    counters = {"fig": 0, "tab": 0, "eq": 0}

    def at_item(m):
        env = m.group(1)
        kind = "fig" if env.startswith("figure") else ("eq" if env in ("equation", "align") else "tab")
        counters[kind] += 1
        notes = [t for k, n, t in issues if k == kind and n == counters[kind]]
        return "".join(f"% CHECK: {t}\n" for t in notes) + m.group(0)
    body = re.sub(r"\\begin\{(figure\*?|table\*?|sidewaystable\*?|equation|align)\}", at_item, body)
    count = [0]

    def bib(m):
        count[0] += 1
        notes = [t for k, n, t in issues if k == "ref" and n == count[0]]
        return "".join(f"% CHECK: {t}\n" for t in notes) + m.group(0)
    body = re.sub(r"\\bibitem(?:\[[^\]]*\])?\{[^}]*\}", bib, body)
    general = [t for k, n, t in issues if k in ("gen", "auth")]
    if general:
        body = "\n" + "".join(f"% CHECK: {t}\n" for t in general) + body
    return join_doc(pre, body, tail)


# =============================================================================================
# 6b. References: formatted by the official IEEE BibTeX style (IEEEtran.bst + IEEEabrv.bib)
# =============================================================================================
BST_CONTROL = """@IEEEtranBSTCTL{IEEEexample:BSTcontrol,
  CTLuse_forced_etal       = "yes",
  CTLmax_names_forced_etal = "5",
  CTLnames_show_etal       = "1"
}
"""  # IEEE template: give all authors' names unless there are six authors or more (then "et al.")


def extract_bib(answer):
    """Split Gemini's answer into the LaTeX and the BibTeX entries after '% BIBTEX BEGIN'."""
    m = re.search(r"%\s*BIBTEX BEGIN\s*\n(.*?)(?:%\s*BIBTEX END|$)", answer, re.S)
    if not m:
        return answer, ""
    bib = "\n".join(re.sub(r"^\s*%\s?", "", l) if l.strip().startswith("%") and "@" in l else l
                    for l in m.group(1).splitlines())
    bib = re.sub(r"^\s*```\w*\s*$", "", bib, flags=re.M)  # code fences Gemini may add
    return answer[:m.start()] + answer[m.end():], sanitize_bib(bib.strip()) + "\n"


RAW_FIELDS = {"url", "doi", "urldate", "eprint"}


def escape_text(value):
    """Escape & % # _ that LaTeX would read as commands (outside $...$ math)."""
    parts = re.split(r"(\$[^$]*\$)", value)
    return "".join(x if x.startswith("$") else re.sub(r"(?<!\\)([&%#_])", r"\\\1", x) for x in parts)


def sanitize_bib(bib):
    """Make every text field safe for LaTeX; web links stay as they are (the url package prints them)."""
    out, pos = [], 0
    for m in re.finditer(r"\b([A-Za-z]+)\s*=\s*([\"{])", bib):
        if m.start() < pos:
            continue
        field, start = m.group(1).lower(), m.end(2) - 1
        if m.group(2) == "{":
            value, end = find_group(bib, start)
            close = "}"
        else:
            i, depth = start + 1, 0
            while i < len(bib):
                ch = bib[i]
                if ch == "{" and bib[i - 1] != "\\":
                    depth += 1
                elif ch == "}" and bib[i - 1] != "\\":
                    depth -= 1
                elif ch == '"' and depth == 0 and bib[i - 1] != "\\":
                    break
                i += 1
            value, end, close = bib[start + 1:i], i + 1, '"'
        if field not in RAW_FIELDS:
            value = escape_text(value)
        out.append(bib[pos:start + 1] + value + close)
        pos = end
    out.append(bib[pos:])
    return "".join(out)


def run_bibtex(latex, bib):
    """Format the references with IEEEtran.bst. Returns the thebibliography text (.bbl) or None."""
    if not bib.strip() or shutil.which("bibtex") is None or shutil.which("pdflatex") is None:
        return None
    pre, body, tail = split_doc(latex)
    order = []
    for group in re.findall(r"\\cite\{([^}]*)\}", body):
        for k in group.split(","):
            if k.strip() and k.strip() not in order:
                order.append(k.strip())
    # a tiny document that cites in the paper's order: IEEEtran.bst numbers by first citation
    doc = ("\\documentclass[conference]{IEEEtran}\n\\begin{document}\n\\bstctlcite{IEEEexample:BSTcontrol}\n"
           + ("\\cite{" + ",".join(order) + "}\n" if order else "")
           + "\\nocite{*}\n\\bibliographystyle{IEEEtran}\n\\bibliography{IEEEabrv,refs}\n\\end{document}\n")
    try:
        with tempfile.TemporaryDirectory() as tmp:
            for src in (IEEETRAN_CLS, IEEETRAN_BST, IEEE_ABRV_BIB):
                if src.exists():
                    shutil.copy(src, tmp)
            if not os.path.exists(os.path.join(tmp, "IEEEabrv.bib")):
                found = subprocess.run(["kpsewhich", "IEEEabrv.bib"], capture_output=True, text=True, encoding="utf-8", errors="replace").stdout.strip()
                if found:
                    shutil.copy(found, tmp)
            with open(os.path.join(tmp, "refs.bib"), "w", encoding="utf-8") as f:
                f.write(BST_CONTROL + "\n" + bib)
            with open(os.path.join(tmp, "refs.tex"), "w", encoding="utf-8") as f:
                f.write(doc)
            subprocess.run(["pdflatex", "-draftmode", "-interaction=nonstopmode", "refs.tex"],
                           cwd=tmp, capture_output=True, timeout=120)
            subprocess.run(["bibtex", "refs"], cwd=tmp, capture_output=True, timeout=120)
            bbl = os.path.join(tmp, "refs.bbl")
            if os.path.exists(bbl):
                with open(bbl, encoding="utf-8", errors="ignore") as f:
                    text = f.read()
                return text if "\\bibitem" in text else None
    except Exception:
        return None
    return None


def resolve_bibliography(latex, bib):
    """Put the IEEEtran.bst-formatted reference list into the paper, so the .tex is self-contained
    (no .bib needed to compile it) and the Word file gets exactly the same references."""
    bbl = run_bibtex(latex, bib)
    if not bbl:
        return latex, False
    if "\\url{" in bbl:  # web links: the url package prints %, #, _ and & in them correctly
        latex = add_package(latex, "url")
    pre, body, tail = split_doc(latex)
    body = re.sub(r"\\bstctlcite\{[^}]*\}\s*", "", body)
    body = re.sub(r"\\bibliographystyle\{[^}]*\}\s*", "", body)
    marker = "% References formatted by the official IEEE BibTeX style IEEEtran.bst (IEEEtranBST2)\n"
    if re.search(r"\\bibliography\{[^}]*\}", body):
        body = re.sub(r"\\bibliography\{[^}]*\}", lambda m: marker + bbl.strip(), body, count=1)
    else:
        body = body.rstrip() + "\n" + marker + bbl.strip() + "\n"
    body = re.sub(r"\\begin\{thebibliography\}.*?\\end\{thebibliography\}",
                  lambda m: m.group(0), body, flags=re.S)
    return join_doc(pre, body, tail), True


def citation_order_note(text):
    """Checks the ORIGINAL paper: were the citations numbered in increasing order of first appearance?"""
    t = text.replace("{[}", "[").replace("{]}", "]")
    lines = t.splitlines()
    end = len(lines)
    for i, line in enumerate(lines):  # stop at the last "References" heading
        plain = re.sub(r"\\[a-zA-Z]+\*?|[{}#*:]", " ", line).strip().lower()
        if plain in ("references", "reference", "bibliography", "references and notes"):
            end = i
    body = "\n".join(lines[:end])
    order = []
    for m in re.finditer(r"\[(\d{1,3}(?:\s*[-–—,]\s*\d{1,3})*)\]", body):
        nums = []
        for part in re.split(r"\s*,\s*", m.group(1)):
            r = re.split(r"\s*[-–—]\s*", part)
            a, b = int(r[0]), int(r[-1])
            nums += list(range(a, b + 1)) if 0 < b - a < 30 else [a, b] if b != a else [a]
        for n in nums:
            if n not in order:
                order.append(n)
    author_year = re.findall(r"\(([A-Z][A-Za-z'\-]+(?: et al\.?| and [A-Z][A-Za-z'\-]+| & [A-Z][A-Za-z'\-]+)?),? "
                             r"((?:19|20)\d{2}[a-z]?)", body)
    if len(author_year) >= 3 and len(author_year) > len(order):
        ex = ", ".join(f"({a}, {y})" for a, y in list(dict.fromkeys(author_year))[:3])
        return (f"Your paper uses author-year citations, e.g., {ex}. IEEE uses numbered citations [1], [2], [3], ... "
                f"in increasing order of first appearance, so they were converted and the reference list was put in "
                f"that order. Please check that each converted number points to the right reference.")
    wrong = [(order[i], order[j]) for i in range(len(order)) for j in range(i + 1, len(order)) if order[j] < order[i]]
    if len(order) < 2 or not wrong:
        return None
    later, earlier = wrong[0]
    seq = ", ".join(f"[{n}]" for n in order[:12]) + (", ..." if len(order) > 12 else "")
    return (f"In your original paper the citations are not in increasing order: [{later}] is cited before [{earlier}] "
            f"(order of first appearance: {seq}). IEEE numbers references in the order they are first cited, so "
            f"the formatted paper renumbers them [1], [2], [3], ... in increasing order and the reference list follows "
            f"that order. Please check the renumbered citations once.")


DEPT_WORDS = r"department|dept\b|school|faculty|division|centre|center|laborator|\blab\b|group|unit\b|programme"
ORG_WORDS = (r"universit|institut|college|academy|polytechnic|laborator|centre|center|hospital|company|corporation|"
             r"\binc\b|\bltd\b|limited|\bllc\b|gmbh|technolog|foundation|agency|organi[sz]ation|council|ministry|"
             r"\biit\b|\bnit\b|\biiit\b|\bschool\b")


def check_authors(latex):
    """Checks each author's affiliation against the IEEE template (Department / Organization / City, Country /
    email) and says exactly what is wrong, showing the author's full affiliation."""
    issues = []
    for i, (name, lines) in enumerate(parse_authors(latex)):
        texts = [l for l, _ in lines]
        problems = []
        if re.match(r"(dr|prof|mr|mrs|ms|er|engr)\.?\s", name, re.I):
            problems.append("remove the title (Dr., Prof.) from the name")
        if re.search(r"\b\d+(st|nd|rd|th)\b", name):
            problems.append("remove the number (1st, 2nd) from the name")
        ph = [l for l in texts if re.search(r"^(?:\\textit\{)?\s*(department name|organization name|name of organization|city, country|"
                                            r"dept\.? name|orcid for|email address)|email address or orcid", l, re.I)]
        if ph:
            problems.append("these lines are template placeholders, not real details: " + "; ".join(f"\"{x}\"" for x in ph[:4])
                            + " (the paper does not give them, or they could not be read)")
        dept = [l for l in texts if re.search(DEPT_WORDS, l, re.I) and l not in ph]
        org = [l for l in texts if re.search(ORG_WORDS, l, re.I) and l not in dept[:1]]
        emails = [l for l in texts if "@" in l]
        places = [l for l, it in lines if "@" not in l and "," in l and not re.search(DEPT_WORDS + "|" + ORG_WORDS, l, re.I)]
        if not dept:
            problems.append("the department is missing")
        elif re.search(r"\bdept\b", dept[0], re.I):
            problems.append("write the department in full (\"Department of ...\", not \"Dept.\")")
        if not org:
            problems.append("the organization (university or company) is missing")
        if [l for l, it in lines if not it and (l in dept[:1] or l in org[:1])]:
            problems.append("the department and organization should be in italics")
        if not places:
            problems.append("the \"City, Country\" line is missing")
        else:
            place = places[0]
            if re.match(r"\s*[A-Z]{2,3}\s*,", place):
                problems.append(f"\"{place}\" uses a state code; give the city name (\"City, Country\")")
            elif place.count(",") > 1:
                problems.append(f"\"{place}\" should be only \"City, Country\"")
        if not emails:
            problems.append("the email address is missing")
        for e in emails:
            if not re.fullmatch(r"[\w.+-]+@[\w-]+(\.[\w-]+)+", e.strip()):
                problems.append(f"the email \"{e}\" looks incorrect")
        if problems:
            current = " / ".join(texts) if texts else "(no affiliation given)"
            issues.append(("auth", i + 1, f"Author {i + 1} \"{name}\": affiliation is incomplete or incorrect - "
                                          f"{'; '.join(problems)}. Current affiliation: {current}. IEEE template: "
                                          f"Department (italic) / Organization (italic) / City, Country / email."))
    return issues


SDG_NAMES = {  # the official names of the 17 UN Sustainable Development Goals
    1: "No Poverty", 2: "Zero Hunger", 3: "Good Health and Well-being", 4: "Quality Education",
    5: "Gender Equality", 6: "Clean Water and Sanitation", 7: "Affordable and Clean Energy",
    8: "Decent Work and Economic Growth", 9: "Industry, Innovation and Infrastructure",
    10: "Reduced Inequalities", 11: "Sustainable Cities and Communities",
    12: "Responsible Consumption and Production", 13: "Climate Action", 14: "Life Below Water",
    15: "Life on Land", 16: "Peace, Justice and Strong Institutions", 17: "Partnerships for the Goals"}


def extract_sdg(answer):
    """Goal numbers Gemini suggests (best first, at most 5) as [{num, name}] with the OFFICIAL SDG name. Anything
    else Gemini may write about them is ignored, so no other wording can reach the paper."""
    m = re.search(r"%\s*SDG BEGIN\s*\n(.*?)(?:%\s*SDG END|(?=%\s*BIBTEX BEGIN)|$)", answer, re.S)
    if not m:
        return answer, []
    out = []
    for line in m.group(1).splitlines():
        num = re.search(r"\b(\d{1,2})\b", re.sub(r"^\s*%\s*SDG", "", line))
        if num and int(num.group(1)) in SDG_NAMES and all(g["num"] != int(num.group(1)) for g in out):
            out.append({"num": int(num.group(1)), "name": SDG_NAMES[int(num.group(1))]})
    return answer[:m.start()] + answer[m.end():], out[:5]


def sdg_text(goals):
    """Exactly the SDG words: "SDG 9 (Industry, Innovation and Infrastructure)" (two goals joined with "and")."""
    return " and ".join(f"SDG {n} ({SDG_NAMES[n]})" for n in goals)


def apply_sdgs(latex, goals, places):
    """Add the author's chosen SDGs (one or two goal numbers) to the paper. Nothing but the SDG number and its
    official name is added: Keywords get "SDG 9" (alphabetical, IEEE style); the Abstract and/or Introduction get
    one short sentence, "This work relates to SDG 9 (Industry, Innovation and Infrastructure)." at the end."""
    goals = [n for n in goals if n in SDG_NAMES][:2]
    if not goals or not places:
        return latex
    if "Keywords" in places:
        m = re.search(r"(\\begin\{IEEEkeywords\})(.*?)(\\end\{IEEEkeywords\})", latex, re.S)
        if m:
            terms = [t.strip().rstrip(".") for t in m.group(2).split(",") if t.strip()]
            terms += [f"SDG {n}" for n in goals if f"SDG {n}" not in terms]
            terms = sorted(dict.fromkeys(terms), key=str.lower)
            latex = latex[:m.start()] + m.group(1) + "\n" + ", ".join(terms) + "\n" + m.group(3) + latex[m.end():]
    sentence = "This work relates to " + sdg_text(goals) + "."
    if "Abstract" in places:
        m = re.search(r"\\begin\{abstract\}(.*?)\\end\{abstract\}", latex, re.S)
        if m:
            latex = latex[:m.start(1)] + m.group(1).rstrip() + " " + sentence + "\n" + latex[m.end(1):]
    if "Introduction" in places:
        pre, body, tail = split_doc(latex)
        secs = list(re.finditer(r"\\section\*?\{([^}]*)\}", body))
        target = next((i for i, s_ in enumerate(secs) if "introduc" in s_.group(1).lower()), None)
        if target is None:
            numbered = [i for i, s_ in enumerate(secs) if not s_.group(0).startswith("\\section*")]
            target = numbered[0] if numbered else None
        if target is not None:
            nxt = re.compile(r"\\section\*?\{|\\begin\{thebibliography\}|\\bibliography\{|% References formatted")
            e = nxt.search(body, secs[target].end())
            end = e.start() if e else len(body)
            body = body[:end].rstrip() + "\n\n" + sentence + "\n\n" + body[end:]
            latex = join_doc(pre, body, tail)
    return latex


def fix_broken_labels(latex):
    """Gemini sometimes garbles a label, e.g. "\\section{...}\\s(ec:architecture}" for
    "\\label{sec:architecture}". Rebuild it from the references that point to it, or drop it."""
    pre, body, tail = split_doc(latex)
    refs = set(re.findall(r"\\(?:eq|auto|c)?ref\{([^}]*)\}", body))
    labels = set(re.findall(r"\\label\{([^}]*)\}", body))

    def repl(m):
        key = m.group(1)
        match = [r for r in refs - labels if r.endswith(key) or key.endswith(r)]
        return "\\label{" + match[0] + "}" if match else ""
    body = re.sub(r"\\(?!label\b|ref\b|eqref\b|cite\b|left\b|right\b|big)[a-zA-Z]+[(\[]([a-zA-Z]*:[\w:.\-]+)[})\]]",
                  repl, body)
    return join_doc(pre, body, tail)


AUTHOR_LINE_CHARS = 40   # about what fits in one third of the page width at the template's author font
LINEBREAKAND = ("\\makeatletter\n\\newcommand{\\linebreakand}{%\n  \\end{@IEEEauthorhalign}\n  \\hfill\\mbox{}\\par\n"
                "  \\mbox{}\\hfill\\begin{@IEEEauthorhalign}\n}\n\\makeatother")


def plain_len(line):
    return len(re.sub(r"\\[a-zA-Z]+\*?|[{}~]", "", line).strip())


def split_author_line(line):
    """A long affiliation line wraps onto two lines (at a comma if it has one), keeping its italics."""
    m = re.fullmatch(r"\s*\\textit\{(.*)\}\s*", line, re.S)
    inner, wrap = (m.group(1), lambda x: "\\textit{" + x + "}") if m else (line.strip(), lambda x: x)
    if plain_len(inner) <= AUTHOR_LINE_CHARS or "@" in inner or " " not in inner.strip():
        return [line.strip()]
    mid = len(inner) / 2
    commas = [i for i, ch in enumerate(inner) if ch == "," and 0 < i < len(inner) - 1]
    if commas:
        i = min(commas, key=lambda k: abs(k - mid))
        a, b = inner[:i + 1], inner[i + 1:]
    else:
        spaces = [i for i, ch in enumerate(inner) if ch == " "]
        i = min(spaces, key=lambda k: abs(k - mid))
        a, b = inner[:i], inner[i + 1:]
    return split_author_line(wrap(a.strip())) + split_author_line(wrap(b.strip()))


def fix_authors(latex):
    """IEEE template author layout: blocks in centred rows of three (left to right, then down), a part-filled
    last row centred. Long affiliation lines wrap onto two lines so three authors fit across the page."""
    pre, body, tail = split_doc(latex)
    a = body.find("\\author{")
    if a < 0:
        return latex
    arg, end = find_group(body, a + len("\\author"))
    blocks = []
    for part in re.split(r"\\(?:linebreak)?and\b", arg):
        n = re.search(r"\\IEEEauthorblockN\{", part)
        f = re.search(r"\\IEEEauthorblockA\{", part)
        if not n:
            continue
        name = find_group(part, n.end() - 1)[0].strip()
        aff = find_group(part, f.end() - 1)[0] if f else ""
        lines = []
        for line in re.split(r"\\\\(?:\[[^\]]*\])?", aff):
            if line.strip():
                lines += split_author_line(line)
        blocks.append("\\IEEEauthorblockN{" + name + "}\n\\IEEEauthorblockA{" + " \\\\\n".join(lines) + "}")
    if not blocks:
        return latex
    per_row = 3 if len(blocks) != 4 else 2   # 4 authors: two rows of two (as balanced as the template)
    rows = [blocks[i:i + per_row] for i in range(0, len(blocks), per_row)]
    new = "\n\\linebreakand\n".join("\n\\and\n".join(r) for r in rows)
    body = body[:a] + "\\author{" + new + "}" + body[end:]
    if len(rows) > 1 and "\\linebreakand" not in pre:
        pre = pre.rstrip() + "\n" + LINEBREAKAND + "\n"
    return join_doc(pre, body, tail)


def fix_missing_images(latex, names):
    """A picture the paper refers to but that is not among the extracted images (for example the Word file only
    holds the text \"media/image1.png\") would print as a box with a file name. Replace it with a clear note and
    tell the author. Returns (latex, issues)."""
    known = set(names)
    issues, missing = [], []

    def fix(m):
        f = m.group(2).strip()
        if f in known:
            return m.group(0)
        missing.append(f)
        return (r"\fbox{\parbox[c][1.6in][c]{0.85\linewidth}{\centering\textit{Picture missing: the image "
                r"file was not found in the submitted paper.}}}")
    latex = re.sub(r"\\includegraphics(\[[^\]]*\])?\{([^}]*)\}", fix, latex)
    for f in dict.fromkeys(missing):
        issues.append(("gen", 0, f"A picture is missing: the paper refers to the image \"{f}\" but no picture with that name is "
                                 f"inside the file you sent. A note was put in its place. Please send the original image "
                                 f"(PNG, JPG or PDF) of that figure."))
    return latex, issues


def prepare_latex(answer, paper, fig_sizes=None, names=None):
    """All automatic fixes, in order. Returns (latex, issues, bib)."""
    answer, _ = extract_sdg(answer)
    answer, bib = extract_bib(answer)
    latex = clean_output(answer)
    latex = enforce_preamble(latex, paper)
    latex = fix_broken_labels(latex)
    author_issues = check_authors(latex)
    latex = fix_authors(latex)
    latex, used_bst = resolve_bibliography(latex, bib)
    latex = remove_template_text(latex)
    latex, where_fixed = fix_where_lists(latex)
    latex, unnumbered = fix_equations(latex)
    latex = fix_cross_references(latex)
    latex = remove_empty_sections(latex)
    latex = fix_references(latex)
    latex = fix_figures(latex, fig_sizes)
    latex = fix_tables(latex)
    latex = place_floats_before_references(latex)
    missing_issues = []
    if names is not None:
        latex, missing_issues = fix_missing_images(latex, names)
    issues = missing_issues + author_issues + check_paper(latex, unnumbered, where_fixed)
    issues += quality_checks(latex, bib)
    if bib and not used_bst:
        issues.append(("gen", 0, "The references could not be formatted with IEEEtran.bst (BibTeX), so the "
                                 "reference list may be incomplete. Check the reference list."))
    latex = mark_issues_in_latex(latex, issues)
    return latex, issues, bib


# =============================================================================================
# 8. PDF: compiled with the official IEEEtran class, comments added for every problem
# =============================================================================================
def package_installed(pkg):
    if shutil.which("kpsewhich") is None:
        return True
    return bool(subprocess.run(["kpsewhich", pkg + ".sty"], capture_output=True, text=True, encoding="utf-8", errors="replace").stdout.strip())


def drop_missing_packages(tex_path):
    """If the server lacks a LaTeX package the paper does not really need, leave it out so the PDF is still made
    (for example algorithmic.sty when packages.txt has no texlive-science)."""
    with open(tex_path, encoding="utf-8") as f:
        tex = f.read()
    pre, body, tail = split_doc(tex)

    def fix(m):
        keep = [p.strip() for p in m.group(2).split(",") if p.strip() and package_installed(p.strip())]
        return f"\\usepackage{m.group(1) or ''}{{{','.join(keep)}}}" if keep else ""
    new_pre = re.sub(r"\\usepackage(\[[^\]]*\])?\{([^}]*)\}", fix, pre)
    if new_pre != pre:
        if "{placeins}" not in new_pre:  # without placeins, \FloatBarrier does not exist
            body = body.replace("\\FloatBarrier", "")
        if "{adjustbox}" not in new_pre:  # without adjustbox, tables are set at their natural width
            body = re.sub(r"\\begin\{adjustbox\}\{[^}]*\}|\\end\{adjustbox\}", "", body)
        with open(tex_path, "w", encoding="utf-8") as f:
            f.write(join_doc(new_pre, body, tail))


def make_pdf(tmp):
    if shutil.which("pdflatex") is None:
        return None, ("PDF: LaTeX is not installed on the server. Check that packages.txt is in GitHub with "
                      "exactly that name, then reboot the app.")
    if IEEETRAN_CLS.exists():
        shutil.copy(IEEETRAN_CLS, os.path.join(tmp, "IEEEtran.cls"))
    try:
        drop_missing_packages(os.path.join(tmp, "main.tex"))
        run = None
        for _ in range(3):
            run = subprocess.run(["pdflatex", "-interaction=nonstopmode", "main.tex"],
                                 cwd=tmp, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=180)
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


def annotate_pdf(pdf_bytes, issues):
    """Add each problem as a comment (sticky note) next to its figure, table, equation or reference."""
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    except Exception:
        return pdf_bytes

    def find(text):
        for page in doc:
            hits = page.search_for(text)
            if hits:
                return page, hits[0]
        return None, None
    for kind, num, text in issues:
        page, box = None, None
        if kind == "fig":
            page, box = find(f"Fig. {num}.")
        elif kind == "tab":
            page, box = find(f"TABLE {roman(num)}")
        elif kind == "eq":
            page, box = find(f"({num})")
        elif kind == "ref":
            page, box = find(f"[{num}]")
        elif kind == "auth":
            who = re.search(r'"([^"]+)"', text)
            page, box = find(who.group(1)) if who else (None, None)
        if page is None:
            page = doc[0]
        point = fitz.Point(max(box.x0 - 16, 4), max(box.y0, 4)) if box else fitz.Point(8, 40)
        annot = page.add_text_annot(point, text, icon="Comment")
        annot.set_info(title="IEEE Formatter")
        annot.update()
    out = doc.tobytes()
    doc.close()
    return out


# =============================================================================================
# 9. Word: built on the official IEEE Word template and its own styles
#    (paper title, Author, Abstract, Keywords, Heading 1-5, Body Text, bullet list, equation,
#     table head, table col head, table copy, figure caption, references)
#    The template's own numbering gives "I.", "A.", "1)", "Fig. 1.", "TABLE I.", "[1]".
# =============================================================================================
PAGE = {  # measured from conference-template-letter.docx and conference-template-a4.docx (twentieths of a point)
    "letter": {"w": 12240, "h": 15840, "title_top": 1080, "top": 1080, "bottom": 1440,
               "title_side": 893, "side": 907, "header": 720, "footer": 720},
    "a4": {"w": 11906, "h": 16838, "title_top": 540, "top": 1080, "bottom": 1440,
           "title_side": 893, "side": 907, "header": 720, "footer": 720},
}
COL_GAP = 360          # 0.25 in between the two columns
EQ_CENTER, EQ_RIGHT = 2520, 5040   # template equation tabs: centre and right edge of a 3.5 in column


def make_sect(paper, cols, start, landscape=False, title=False, balance=False, extra_side=0):
    p = PAGE[paper]
    sect = OxmlElement("w:sectPr")
    t = OxmlElement("w:type")
    t.set(qn("w:val"), start)
    sect.append(t)
    size = OxmlElement("w:pgSz")
    w, h = (p["h"], p["w"]) if landscape else (p["w"], p["h"])
    size.set(qn("w:w"), str(w))
    size.set(qn("w:h"), str(h))
    if landscape:
        size.set(qn("w:orient"), "landscape")
    sect.append(size)
    mar = OxmlElement("w:pgMar")
    side = (p["title_side"] if title else p["side"]) + int(extra_side)
    for k, v in (("top", p["title_top"] if title else p["top"]), ("right", side), ("bottom", p["bottom"]),
                 ("left", side), ("header", p["header"]), ("footer", p["footer"]), ("gutter", 0)):
        mar.set(qn("w:" + k), str(v))
    sect.append(mar)
    c = OxmlElement("w:cols")
    c.set(qn("w:num"), str(cols))
    c.set(qn("w:space"), str(COL_GAP))
    sect.append(c)
    return sect


def merge_template_numbering(docx_path, template_bytes):
    """Pandoc keeps the template's numbering formats but drops the links its styles use (headings,
    Fig. 1., TABLE I., [1], bullets). Put those links back. Returns Pandoc's bullet-list numIds."""
    tz = zipfile.ZipFile(io.BytesIO(template_bytes))
    tnum = tz.read("word/numbering.xml").decode("utf8")
    with zipfile.ZipFile(docx_path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    pnum = files.get("word/numbering.xml", b"").decode("utf8")
    if not pnum:
        files["word/numbering.xml"] = tnum.encode("utf8")
        pnum = tnum
        p_nums = []
    else:
        p_nums = re.findall(r"<w:num\b[^>]*>.*?</w:num>", pnum, re.S)
    p_abs = {re.search(r'w:abstractNumId="(\d+)"', a).group(1): a
             for a in re.findall(r"<w:abstractNum\b.*?</w:abstractNum>", pnum, re.S)}
    t_abs = {re.search(r'w:abstractNumId="(\d+)"', a).group(1): a
             for a in re.findall(r"<w:abstractNum\b.*?</w:abstractNum>", tnum, re.S)}
    have_nums = set(re.findall(r'<w:num w:numId="(\d+)"', pnum))
    t_nums = [n for n in re.findall(r"<w:num\b[^>]*>.*?</w:num>", tnum, re.S)
              if re.search(r'w:numId="(\d+)"', n).group(1) not in have_nums]
    bullet_ids = set()
    for n in p_nums:  # Pandoc's own lists
        nid = re.search(r'w:numId="(\d+)"', n).group(1)
        aid = re.search(r'<w:abstractNumId w:val="(\d+)"', n).group(1)
        abs_xml = p_abs.get(aid, "")
        fmt = re.search(r'<w:numFmt w:val="([^"]+)"', abs_xml)
        if not fmt or fmt.group(1) == "bullet":
            bullet_ids.add(nid)
        elif abs_xml and aid not in t_abs:  # Pandoc's own ordered lists print 1), 2) like IEEE
            pnum = pnum.replace(abs_xml, abs_xml.replace('w:val="%1."', 'w:val="%1)"'))
    missing_abs = [t_abs[aid] for n in t_nums for aid in re.findall(r'<w:abstractNumId w:val="(\d+)"', n)
                   if aid not in p_abs and aid in t_abs]
    if missing_abs:
        first_num = re.search(r"<w:num\b", pnum)
        cut = first_num.start() if first_num else pnum.rfind("</w:numbering>")
        pnum = pnum[:cut] + "".join(dict.fromkeys(missing_abs)) + pnum[cut:]
    pnum = pnum.replace("</w:numbering>", "".join(t_nums) + "</w:numbering>")
    files["word/numbering.xml"] = pnum.encode("utf8")
    rels = files.get("word/_rels/document.xml.rels", b"").decode("utf8")
    if "numbering.xml" not in rels:
        rels = rels.replace("</Relationships>", '<Relationship Id="rIdNum1" Type="http://schemas.openxmlformats.org/'
                            'officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>')
        files["word/_rels/document.xml.rels"] = rels.encode("utf8")
        ct = files["[Content_Types].xml"].decode("utf8")
        if "numbering.xml" not in ct:
            ct = ct.replace("</Types>", '<Override PartName="/word/numbering.xml" ContentType="application/'
                            'vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>')
            files["[Content_Types].xml"] = ct.encode("utf8")
    with zipfile.ZipFile(docx_path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in files.items():
            z.writestr(n, b)
    return bullet_ids


def parse_authors(latex):
    """[(name, [affiliation lines])] from the \\author block."""
    pre, body, tail = split_doc(latex)
    a = body.find("\\author{")
    if a < 0:
        return []
    arg, _ = find_group(body, a + len("\\author"))
    people = []
    for part in re.split(r"\\(?:linebreak)?and\b", arg):
        n = re.search(r"\\IEEEauthorblockN\{", part)
        f = re.search(r"\\IEEEauthorblockA\{", part)
        name = find_group(part, n.end() - 1)[0] if n else ""
        aff = find_group(part, f.end() - 1)[0] if f else ""
        lines = []
        for line in re.split(r"\\\\", aff):
            line = line.strip()
            if not line:
                continue
            italic = line.startswith("\\textit{")
            line = re.sub(r"\\textit\{(.*)\}", r"\1", line)
            line = re.sub(r"\\textsuperscript\{([^}]*)\}", r"\1", line)
            line = re.sub(r"\\[a-zA-Z]+\{([^}]*)\}", r"\1", line).replace("\\&", "&").replace("~", " ")
            lines.append((line.strip(), italic))
        name = re.sub(r"\\[a-zA-Z]+\{([^}]*)\}", r"\1", name).replace("~", " ").strip()
        if name:
            people.append((name, lines))
    return people


def keywords_of(latex):
    m = re.search(r"\\begin\{IEEEkeywords\}(.*?)\\end\{IEEEkeywords\}", latex, re.S)
    return " ".join(m.group(1).split()).strip() if m else ""


def latex_for_word(latex):
    """Turn the IEEEtran LaTeX into plain LaTeX for Pandoc. Numbers that LaTeX would print
    (citations, equation, figure, table and section references) are written in, because Word's own
    template numbering handles headings, captions and the reference list."""
    pre, body, tail = split_doc(latex)
    t = body
    t = replace_command(t, "url", lambda a: "\\url{" + re.sub(r"(?<!\\)%", r"\\%", a) + "}")
    t = re.sub(r"(?<!\\)%[^\n]*", "", t)  # comments (CHECK notes become Word comments instead); keeps \\%
    t = re.sub(r"\\IEEEoverridecommandlockouts|\\maketitle|\\FloatBarrier", "", t)
    if "\\author{" in t:
        a = t.find("\\author{")
        _, end = find_group(t, a + len("\\author"))
        t = t[:a] + t[end:]
    # stray author commands left outside \author{} (badly formed input) would stop Pandoc
    t = replace_command(t, "IEEEauthorblockN", lambda a: "")
    t = replace_command(t, "IEEEauthorblockA", lambda a: "")
    t = re.sub(r"(?m)^\s*\\and\s*$", "", t)
    t = re.sub(r"\\begin\{IEEEkeywords\}.*?\\end\{IEEEkeywords\}", "\n\nKEYWORDSHERE\n\n", t, flags=re.S)
    t = replace_command(t, "thanks", lambda a: "")
    t = re.sub(r"\\begin\{adjustbox\}\{[^}]*\}|\\end\{adjustbox\}", "", t)

    # numbers LaTeX would print
    keys = re.findall(r"\\bibitem(?:\[[^\]]*\])?\{([^}]*)\}", t)
    refnum = {k.strip(): i + 1 for i, k in enumerate(keys)}
    labels = {}
    eq = 0
    for m in re.finditer(r"\\begin\{(equation|align)\}(.*?)\\end\{\1\}", t, re.S):
        if m.group(1) == "align":
            lines = [l for l in re.split(r"\\\\", m.group(2)) if l.strip()]
            for l in lines:
                if "\\nonumber" not in l and "\\notag" not in l:
                    eq += 1
                    for lab in re.findall(r"\\label\{([^}]*)\}", l):
                        labels[lab] = str(eq)
        else:
            eq += 1
            for lab in re.findall(r"\\label\{([^}]*)\}", m.group(2)):
                labels[lab] = str(eq)
    fig = tab = 0
    for m in re.finditer(r"\\begin\{(figure\*?|table\*?|sidewaystable\*?)\}(.*?)\\end\{\1\}", t, re.S):
        if m.group(1).startswith("figure"):
            fig += 1
            num = str(fig)
        else:
            tab += 1
            num = roman(tab)
        for lab in re.findall(r"\\label\{([^}]*)\}", m.group(2)):
            labels[lab] = num
    sec = sub = 0
    for m in re.finditer(r"\\(section|subsection)(\*?)\{[^}]*\}(\\label\{([^}]*)\})?", t):
        if m.group(2):
            continue
        if m.group(1) == "section":
            sec += 1
            sub = 0
            if m.group(4):
                labels[m.group(4)] = roman(sec)
        else:
            sub += 1
            if m.group(4):
                labels[m.group(4)] = f"{roman(sec)}-{chr(64 + sub)}"

    def cites(arg):
        nums = sorted({refnum[k.strip()] for k in arg.split(",") if k.strip() in refnum})
        if not nums:
            return "[?]"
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
    t = replace_command(t, "cite", cites)
    t = replace_command(t, "eqref", lambda a: "(" + labels.get(a.strip(), "?") + ")")
    t = replace_command(t, "ref", lambda a: labels.get(a.strip(), "?"))
    t = re.sub(r"\\label\{[^}]*\}", "", t)
    t = re.sub(r"\\(nonumber|notag)\b", "", t)

    # Wide or landscape tables and figures get a marker; Pandoc only knows plain table/figure
    t = re.sub(r"\\begin\{sidewaystable\*?\}", lambda m: "\n\nLANDSTART\n\n\\begin{table}", t)
    t = re.sub(r"\\end\{sidewaystable\*?\}", lambda m: "\\end{table}", t)
    t = re.sub(r"\\begin\{(table|figure)\*\}(\[[^\]]*\])?", lambda m: "\n\nWIDESTART\n\n\\begin{" + m.group(1) + "}", t)
    t = re.sub(r"\\end\{(table|figure)\*\}", lambda m: "\\end{" + m.group(1) + "}", t)
    t = re.sub(r"\\footnotesize\b", "", t)
    t = re.sub(r">\{[^{}]*\}", "", t)  # LaTeX-only column formatting (>{\\centering...}) confuses Pandoc

    # Reference list: one marked paragraph per reference; the template style numbers them [1], [2] ...
    def bib(m):
        src = re.sub(r"\\BIBentry\w+|\\newblock|\\BIBdecl", "", m.group(1))
        src = re.sub(r"\\hskip[^\\]*\\relax", " ", src)  # IEEEtran.bst spacing commands
        src = re.sub(r"\\BIBforeignlanguage\{[^}]*\}", "", src)
        items = re.split(r"\\bibitem(?:\[[^\]]*\])?\{[^}]*\}", src)[1:]
        return "\\section*{References}\n\n" + "\n\n".join("REFITEM " + x.strip() for x in items) + "\n\n"
    t = re.sub(r"\\begin\{thebibliography\}\{[^}]*\}(.*?)\\end\{thebibliography\}", bib, t, flags=re.S)
    keep = "\n".join(l for l in pre.splitlines() if re.match(r"\\(newcommand|renewcommand|DeclareMathOperator)", l.strip())
                     and l.count("{") == l.count("}") and "linebreakand" not in l)
    return "\\documentclass{article}\n\\usepackage{amsmath,amssymb}\n" + keep + "\n\\begin{document}\n" + t + \
           "\n\\end{document}\n"


def style_id(d, name):
    s = next((x for x in d.styles if x.name and x.name.lower() == name.lower()), None)
    return s


def set_style(p, d, name):
    s = style_id(d, name)
    if s is not None:
        p.style = s


def add_run(p_el, text, italic=None, bold=None, size=None, font=None):
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    if font:
        f = OxmlElement("w:rFonts")
        for a in ("ascii", "hAnsi", "cs"):
            f.set(qn("w:" + a), font)
        rpr.append(f)
    for flag, tag in ((bold, "w:b"), (italic, "w:i")):
        if flag is not None:
            e = OxmlElement(tag)
            if not flag:
                e.set(qn("w:val"), "0")
            rpr.append(e)
    if size:
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(int(size * 2)))
        rpr.append(sz)
    if len(rpr):
        r.append(rpr)
    tx = OxmlElement("w:t")
    tx.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    tx.text = text
    r.append(tx)
    p_el.append(r)
    return r


def new_paragraph(d, style_name):
    p = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    s = style_id(d, style_name)
    if s is not None:
        ps = OxmlElement("w:pStyle")
        ps.set(qn("w:val"), s.style_id)
        ppr.append(ps)
    p.append(ppr)
    return p


AUTHOR_PT = 9  # the IEEE Word template sets every author line (name and affiliation) to 9 pt


def auto_spacing(ppr, before=True, after=False):
    """Word 'auto' paragraph spacing, as the template uses on the title and the first author row."""
    sp = OxmlElement("w:spacing")
    if before:
        sp.set(qn("w:before"), "100")
        sp.set(qn("w:beforeAutospacing"), "1")
    if after:
        sp.set(qn("w:after"), "100")
        sp.set(qn("w:afterAutospacing"), "1")
    for old in ppr.findall(qn("w:spacing")):
        ppr.remove(old)
    ppr.append(sp)


def build_author_block(d, people, anchor, paper):
    """IEEE Word template author block: authors left to right, then down; each row is a continuous
    section with one column per author (up to three), separated by column breaks; each author is one
    paragraph in the template's Author style with line breaks: name, department (italic), organization
    (italic), City, Country, email - every line 9 pt, exactly like the template. A part-filled last row
    is centred."""
    page_in = (PAGE[paper]["w"] - 2 * PAGE[paper]["title_side"]) / 1440
    gap = 216  # 10.8 pt between author columns, as in the template
    # The Word template puts up to 4 authors per row (a third row only for more than 8 authors). If any line is
    # too long for a quarter-page column at 9 pt it would break mid-word, so then use 3 per row (as in LaTeX).
    # lines may wrap between words (the template's own sample does); a single word (e.g., an email) must fit
    longest = max(len(w) for name, lines in people for t in [name] + [l for l, _ in lines] for w in t.split())
    quarter_pt = ((page_in * 1440 - 3 * gap) / 4) / 20
    per_row = 2 if len(people) == 4 else 3  # rows of three (3 + 3 + 3 ...), the same as the LaTeX/PDF version
    rows = [people[i:i + per_row] for i in range(0, len(people), per_row)]
    last = anchor
    for ri, row in enumerate(rows):
        n = len(row)
        # one paragraph per row, authors separated by column breaks - exactly like the template
        p = new_paragraph(d, "Author")
        ppr = p.find(qn("w:pPr"))
        if ri == 0:
            auto_spacing(ppr, before=True)
        else:  # the template leaves two blank 9 pt lines plus auto spacing between rows (about 39 pt)
            sp = OxmlElement("w:spacing")
            sp.set(qn("w:before"), "754")
            ppr.append(sp)
        rpr = OxmlElement("w:rPr")  # paragraph mark 9 pt too, as in the template
        for tag in ("w:sz", "w:szCs"):
            e = OxmlElement(tag)
            e.set(qn("w:val"), str(AUTHOR_PT * 2))
            rpr.append(e)
        ppr.append(rpr)
        partial = n < per_row and ri > 0
        for i, (name, lines) in enumerate(row):
            if i > 0 or partial:  # a part-filled row starts after an empty spacer column
                r = OxmlElement("w:r")
                br = OxmlElement("w:br")
                br.set(qn("w:type"), "column")
                r.append(br)
                p.append(r)
            add_run(p, name, size=AUTHOR_PT)
            for text, italic in lines:
                r = OxmlElement("w:r")
                r.append(OxmlElement("w:br"))
                p.append(r)
                add_run(p, text, italic=italic or None, size=AUTHOR_PT)
        if partial:  # a column break after the last author keeps its lines together (no column balancing split)
            r = OxmlElement("w:r")
            br = OxmlElement("w:br")
            br.set(qn("w:type"), "column")
            r.append(br)
            p.append(r)
        sect = make_sect(paper, n, "continuous", title=True)  # the row's section ends here
        if partial:
            # a part-filled row keeps the full rows' column width and is centred, like the template:
            # explicit columns = [spacer][author]...[author][spacer]
            total = page_in * 1440
            col_tw = int((total - (per_row - 1) * gap) / per_row)
            spacer = int((total - n * col_tw - (n + 1) * gap) / 2)
            cols = sect.find(qn("w:cols"))
            cols.set(qn("w:num"), str(n + 2))
            cols.set(qn("w:equalWidth"), "0")
            for k, width in enumerate([spacer] + [col_tw] * n + [spacer]):
                c = OxmlElement("w:col")
                c.set(qn("w:w"), str(width))
                if k < n + 1:
                    c.set(qn("w:space"), str(gap))
                cols.append(c)
        sect.find(qn("w:cols")).set(qn("w:space"), str(gap))
        ppr.append(sect)
        last.addnext(p)
        last = p
    # The template ends the author block with an empty Author paragraph (11 pt, auto spacing before);
    # that is the space between the affiliations and the abstract.
    gap_p = new_paragraph(d, "Author")
    gppr = gap_p.find(qn("w:pPr"))
    sp = OxmlElement("w:spacing")  # exact value, so the gap is the template's 26.6 pt in every Word version
    sp.set(qn("w:before"), "252")
    sp.set(qn("w:after"), "0")
    gppr.append(sp)
    gppr.append(make_sect(paper, 1, "continuous", title=True))
    last.addnext(gap_p)
    last = gap_p
    return last


def wide_section(body_el, marker_p, paper, landscape):
    """Everything between the marker and the end of the next table/figure goes in its own one-column
    section (full page width, or a landscape page)."""
    for r in marker_p.findall(qn("w:r")):
        marker_p.remove(r)
    ppr = marker_p.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        marker_p.insert(0, ppr)
    for old in ppr.findall(qn("w:pStyle")):
        ppr.remove(old)
    ppr.append(make_sect(paper, 2, "continuous"))  # ends the two-column text above
    nxt = marker_p.getnext()
    end_el = None
    while nxt is not None:
        if nxt.tag == qn("w:tbl") or nxt.findall(".//" + qn("w:drawing")):
            end_el = nxt
            cap = nxt.getnext()  # a figure caption follows its picture
            if nxt.tag != qn("w:tbl") and cap is not None and cap.tag == qn("w:p") and not cap.findall(".//" + qn("w:drawing")):
                end_el = cap
            break
        nxt = nxt.getnext()
    if end_el is None:
        return
    pic = nxt if nxt.tag != qn("w:tbl") else None
    if pic is not None:  # a full-width figure spans both columns (7.16 in)
        for ext in pic.iter(qn("wp:extent")):
            cx, cy = int(ext.get("cx")), int(ext.get("cy"))
            new_cx = int(7.0 * 914400)
            ext.set("cx", str(new_cx))
            ext.set("cy", str(int(cy * new_cx / cx)))
        for ext in pic.iter(qn("a:ext")):
            cx, cy = int(ext.get("cx")), int(ext.get("cy"))
            if cx:
                ext.set("cx", str(int(7.0 * 914400)))
                ext.set("cy", str(int(cy * 7.0 * 914400 / cx)))
    after = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:before"), "0")
    sp.set(qn("w:after"), "120")
    ppr.append(sp)
    ppr.append(make_sect(paper, 1, "nextPage" if landscape else "continuous", landscape=landscape))
    after.append(ppr)
    end_el.addnext(after)
    if landscape:
        after.set("landscape-end", "1")


def finish_word(path, latex, issues, paper, template_bytes):
    bullet_ids = merge_template_numbering(path, template_bytes)
    d = docx.Document(path)
    body = d.element.body
    people = parse_authors(latex)
    keywords = keywords_of(latex)
    paras = list(d.paragraphs)

    # --- remove stray empty paragraphs Pandoc leaves between blocks (they add blank lines) ---
    for el in list(body):
        if el.tag == qn("w:p") and not "".join(t.text or "" for t in el.iter(qn("w:t"))).strip() \
                and el.find(".//" + qn("w:drawing")) is None and el.find(".//" + qn("m:oMath")) is None \
                and el.find(".//" + qn("m:oMathPara")) is None and el.find(".//" + qn("w:sectPr")) is None:
            body.remove(el)
    # a figure with several images ((a), (b)) comes from Pandoc as a borderless table of pictures; IEEE stacks
    # them in the column like the LaTeX version, so turn it back into picture paragraphs (not a styled table)
    for tbl in list(body.findall(qn("w:tbl"))):
        text = "".join(t.text or "" for t in tbl.iter(qn("w:t"))).strip()
        pics = [p for p in tbl.iter(qn("w:p")) if p.find(".//" + qn("w:drawing")) is not None]
        if pics and not text:
            for pic in pics:
                tbl.addprevious(pic)
            body.remove(tbl)
    paras = list(d.paragraphs)

    # --- styles: map Pandoc's names onto the IEEE template's styles ---
    eq_number = 0
    in_refs = False
    title_p = None
    for p in paras:
        el = p._element
        ps = el.find(qn("w:pPr") + "/" + qn("w:pStyle")) if el.find(qn("w:pPr")) is not None else None
        name = {"Title": "Title", "AbstractTitle": "Abstract Title", "Abstract": "Abstract",
                "ImageCaption": "Image Caption", "TableCaption": "Table Caption",
                "FirstParagraph": "Body Text", "BodyText": "Body Text", "Compact": "Body Text",
                "CaptionedFigure": "Figure"}.get(ps.get(qn("w:val")) if ps is not None else "", None)
        if name is None:
            name = p.style.name if p.style is not None else ""
        text = p.text.strip()
        if name == "Title":
            set_style(p, d, "paper title")
            auto_spacing(el.get_or_add_pPr(), before=True, after=True)
            title_p = p
        elif name in ("Abstract Title", "AbstractTitle"):
            el.getparent().remove(el)
        elif name == "Abstract":
            set_style(p, d, "Abstract")
            first = el.find(qn("w:r"))
            r = OxmlElement("w:r")
            rpr = OxmlElement("w:rPr")
            rpr.append(OxmlElement("w:i"))
            r.append(rpr)
            tx = OxmlElement("w:t")
            tx.text = "Abstract\u2014"
            r.append(tx)
            if first is not None:
                first.addprevious(r)
            else:
                el.append(r)
        elif text == "KEYWORDSHERE":
            for r in el.findall(qn("w:r")):
                el.remove(r)
            set_style(p, d, "Keywords")
            add_run(el, "Keywords\u2014" + keywords, italic=True)
        elif name.startswith("Heading"):
            if re.fullmatch(r"acknowledge?ments?|references", text, re.I):
                set_style(p, d, "Heading 5")
                in_refs = text.lower() == "references"
            else:
                level = int(re.search(r"\d", name).group(0)) if re.search(r"\d", name) else 1
                set_style(p, d, f"Heading {min(level, 4)}")
        elif text.startswith("REFITEM"):
            set_style(p, d, "references")
            p.paragraph_format.left_indent = Pt(17.7)  # template: 17.7 pt hanging indent for [n]
            p.paragraph_format.first_line_indent = Pt(-17.7)
            for t in el.iter(qn("w:t")):
                if t.text and "REFITEM" in t.text:
                    t.text = t.text.replace("REFITEM ", "", 1).replace("REFITEM", "", 1)
                    break
        elif name in ("Image Caption", "ImageCaption"):
            set_style(p, d, "figure caption")
        elif name in ("Table Caption", "TableCaption"):
            set_style(p, d, "table head")
            p.paragraph_format.keep_with_next = True
        elif el.find(qn("m:oMathPara")) is not None:
            # display equation: template "equation" style, centre tab, number at the right edge
            eq_number += 1
            set_style(p, d, "equation")
            mp = el.find(qn("m:oMathPara"))
            maths = mp.findall(qn("m:oMath"))
            ppr = el.get_or_add_pPr()
            tabs = OxmlElement("w:tabs")
            for val, pos in (("center", EQ_CENTER), ("right", EQ_RIGHT)):
                tb = OxmlElement("w:tab")
                tb.set(qn("w:val"), val)
                tb.set(qn("w:pos"), str(pos))
                tabs.append(tb)
            ppr.append(tabs)
            tab_run = OxmlElement("w:r")
            tab_run.append(OxmlElement("w:tab"))
            mp.addprevious(tab_run)
            for mth in maths:
                mp.addprevious(mth)
            tab_run2 = OxmlElement("w:r")
            tab_run2.append(OxmlElement("w:tab"))
            mp.addprevious(tab_run2)
            num_run = add_run(el, f"({eq_number})", font="Times New Roman")
            mp.addprevious(num_run)
            el.remove(mp)
        elif el.findall(".//" + qn("w:drawing")):
            set_style(p, d, "Normal")
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.space_before = Pt(6)
        elif text in ("WIDESTART", "LANDSTART"):
            pass
        else:
            numpr = el.find(qn("w:pPr") + "/" + qn("w:numPr")) if el.find(qn("w:pPr")) is not None else None
            if numpr is not None:
                nid = numpr.find(qn("w:numId")).get(qn("w:val"))
                if nid in bullet_ids:
                    el.find(qn("w:pPr")).remove(numpr)
                    set_style(p, d, "bullet list")
                else:
                    set_style(p, d, "Body Text")
                    p.paragraph_format.first_line_indent = Pt(-14.4)
                    p.paragraph_format.left_indent = Pt(28.8)
            else:
                set_style(p, d, "Body Text")

    # Text right after an equation that continues the sentence ("where ...") is not indented
    plist = list(d.paragraphs)
    for i, p in enumerate(plist[:-1]):
        if p.style is not None and p.style.name == "equation":
            nxt = plist[i + 1]
            if nxt.style is not None and nxt.style.name == "Body Text" and re.match(r"(where|with|and|in which|for)\b", nxt.text.strip()):
                nxt.paragraph_format.first_line_indent = Pt(0)

    # Greek letters upright in equations (IEEE: italicize Roman symbols, but not Greek symbols)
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

    # Figures: column width (3.5 in) and centred; wide figures get the full width later
    # a very tall figure is scaled down so it fits in the column together with its caption; the parts of one
    # figure ((a), (b)) share that height
    text_h = (PAGE[paper]["h"] - PAGE[paper]["top"] - PAGE[paper]["bottom"]) / 1440
    groups, run = [], []
    for el in body:
        inl = list(el.iter(qn("wp:inline"))) if el.tag == qn("w:p") else []
        if inl:
            run += inl
        elif run:
            groups.append(run)
            run = []
    if run:
        groups.append(run)
    from docx.shape import InlineShape
    for group in groups:
        max_h = Inches(0.6 * text_h / len(group))
        for inl in group:
            shape = InlineShape(inl)
            if shape.width and shape.height:
                ratio = shape.height / shape.width
                w = Inches(3.45)
                if w * ratio > max_h:
                    w = int(max_h / ratio)
                shape.width = Emu(int(w))
                shape.height = Emu(int(w * ratio))

    # Tables: template style (grid lines, "table col head" header row, "table copy" body, 8 pt)
    for tbl in d.tables:
        tblpr = tbl._tbl.tblPr
        for old in tblpr.findall(qn("w:tblBorders")):
            tblpr.remove(old)
        for old in tblpr.findall(qn("w:tblStyle")) + tblpr.findall(qn("w:tblCellMar")) + tblpr.findall(qn("w:tblLook")):
            tblpr.remove(old)
        borders = OxmlElement("w:tblBorders")  # template: single 1/4 pt lines on every edge
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b = OxmlElement("w:" + edge)
            b.set(qn("w:val"), "single")
            b.set(qn("w:sz"), "2")
            b.set(qn("w:space"), "0")
            b.set(qn("w:color"), "auto")
            borders.append(b)
        tblpr.append(borders)
        mar = OxmlElement("w:tblCellMar")  # template (Normal Table): 5.4 pt left/right, 0 top/bottom
        for edge, v in (("top", 0), ("left", 108), ("bottom", 0), ("right", 108)):
            e = OxmlElement("w:" + edge)
            e.set(qn("w:w"), str(v))
            e.set(qn("w:type"), "dxa")
            mar.append(e)
        tblpr.append(mar)
        w = tblpr.find(qn("w:tblW"))
        if w is None:
            w = OxmlElement("w:tblW")
            tblpr.append(w)
        w.set(qn("w:type"), "pct")
        w.set(qn("w:w"), "5000")
        jc = tblpr.find(qn("w:jc"))
        if jc is None:
            jc = OxmlElement("w:jc")
            tblpr.append(jc)
        jc.set(qn("w:val"), "center")
        for ri, row in enumerate(tbl.rows):
            for cell in row.cells:
                tcpr = cell._tc.get_or_add_tcPr()  # template: cell text centred vertically
                for old in tcpr.findall(qn("w:vAlign")):
                    tcpr.remove(old)
                va = OxmlElement("w:vAlign")
                va.set(qn("w:val"), "center")
                tcpr.append(va)
                for cp in cell.paragraphs:
                    set_style(cp, d, "table col head" if ri == 0 else "table copy")
                    numeric = bool(cp.text.strip()) and bool(NUMERIC.match(cp.text.strip().replace("%", "")))
                    if ri == 0 or numeric:  # headers centred (template); numbers centred like LaTeX "c"
                        cp.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    else:  # text cells keep the template's "table copy" alignment (justified)
                        ppr_c = cp._element.find(qn("w:pPr"))
                        if ppr_c is not None:
                            for jc_old in ppr_c.findall(qn("w:jc")):
                                ppr_c.remove(jc_old)
        # a little space between the table and the text after it
        nxt = tbl._tbl.getnext()
        if nxt is not None and nxt.tag == qn("w:p") and nxt.find(".//" + qn("w:sectPr")) is None:
            nps = nxt.find(".//" + qn("w:pStyle"))
            if nps is not None and nps.get(qn("w:val")) == "BodyText":  # same 6 pt as between paragraphs
                docx.text.paragraph.Paragraph(nxt, tbl._parent).paragraph_format.space_before = Pt(6)
        # keep the table in one piece (Word moves it to the next column rather than splitting it)
        for ri, row in enumerate(tbl.rows):
            trpr = row._tr.get_or_add_trPr()
            for old in list(trpr):
                trpr.remove(old)
            trpr.append(OxmlElement("w:cantSplit"))  # template row settings
            hgt = OxmlElement("w:trHeight")  # rows at least 12 pt high
            hgt.set(qn("w:val"), "240")
            trpr.append(hgt)
            if ri == 0:
                trpr.append(OxmlElement("w:tblHeader"))  # header row repeats if a table runs on
            if ri < len(tbl.rows) - 1:
                for cell in row.cells:
                    for cp in cell.paragraphs:
                        cp.paragraph_format.keep_with_next = True
        # column widths follow the content (longest text, capped), like LaTeX's l/c/p columns
        ncols = len(tbl.columns)
        longest = [6] * ncols
        for ri, row in enumerate(tbl.rows):
            for ci, cell in enumerate(row.cells[:ncols]):
                text = cell.text.strip()
                # bold headers are wider; long header words must not break mid-word
                need = max([len(text)] + [len(w) * 1.25 + 1 for w in text.split()]) if ri == 0 else len(text)
                longest[ci] = max(longest[ci], min(need, 40))
        total_w = 5040  # one column; wide tables are stretched to 100% by their section
        grid = tbl._tbl.tblGrid.findall(qn("w:gridCol"))
        for ci, g in enumerate(grid[:ncols]):
            g.set(qn("w:w"), str(int(total_w * longest[ci] / sum(longest))))
        for row in tbl.rows:
            for ci, cell in enumerate(row.cells[:ncols]):
                cell.width = Emu(int(Inches(3.5) * longest[ci] / sum(longest)))

    # --- page layout: title and authors full width, then two columns ---
    final = body.find(qn("w:sectPr"))
    if final is not None:
        body.remove(final)
    anchor = title_p._element if title_p is not None else next(el for el in body if el.tag == qn("w:p"))
    anchor.get_or_add_pPr().append(make_sect(paper, 1, "nextPage", title=True))
    if people:
        build_author_block(d, people, anchor, paper)

    for p in list(d.paragraphs):
        if p.text.strip() in ("WIDESTART", "LANDSTART"):
            # a heading kept with the last paragraph before a section break stops Word balancing the
            # columns above a full-width table, so release it there
            prev = p._element.getprevious()
            for _ in range(2):
                if prev is None:
                    break
                ps = prev.find(".//" + qn("w:pStyle"))
                if ps is not None and ps.get(qn("w:val", )).startswith("Heading"):
                    kn = OxmlElement("w:keepNext")
                    kn.set(qn("w:val"), "0")
                    prev.get_or_add_pPr().append(kn) if hasattr(prev, "get_or_add_pPr") else prev.find(qn("w:pPr")).append(kn)
                prev = prev.getprevious()
            wide_section(body, p._element, paper, p.text.strip() == "LANDSTART")
    # after a landscape page the text continues on a new portrait page
    sects = [s for s in body.iter(qn("w:sectPr"))]
    for prev, cur in zip(sects, sects[1:]):
        pg = prev.find(qn("w:pgSz"))
        if pg is not None and pg.get(qn("w:orient")) == "landscape":
            cur.find(qn("w:type")).set(qn("w:val"), "nextPage")
    for el in body.iter(qn("w:p")):
        if "landscape-end" in el.attrib:
            del el.attrib["landscape-end"]

    # balanced columns on the last page: end the text with a continuous section break
    end_p = OxmlElement("w:p")
    eppr = OxmlElement("w:pPr")
    eppr.append(make_sect(paper, 2, "continuous"))
    end_p.append(eppr)
    body.append(end_p)
    body.append(make_sect(paper, 2, "continuous"))

    # --- problems as Word comments on the figure, table, equation or reference ---
    by_style = {"fig": "figure caption", "tab": "table head", "eq": "equation", "ref": "references"}
    styled = {k: [p for p in d.paragraphs if p.style is not None and p.style.name == v] for k, v in by_style.items()}
    for kind, num, text in issues:
        targets = styled.get(kind, [])
        target = targets[num - 1] if 0 < num <= len(targets) else None
        if kind == "auth":
            who = re.search(r'"([^"]+)"', text)
            target = next((p for p in d.paragraphs if who and who.group(1) in p.text), None)
        if target is None:
            target = title_p
        if target is not None and target.runs:
            try:
                d.add_comment(target.runs, text=text, author="IEEE Formatter", initials="IF")
            except Exception:
                pass
    d.save(path)


def repair_line(line, aggressive=False):
    """Make one broken LaTeX line safe for Pandoc: drop garbled label-like commands, balance the braces and,
    if that is not enough, keep only the text."""
    line = re.sub(r"\\[a-zA-Z]*[(\[][a-zA-Z]*:[\w:.\-]*[})\]]?", "", line)  # e.g. \s(ec:architecture}
    if aggressive:
        line = re.sub(r"\\(?!section|subsection|subsubsection|textbf|textit|emph)[a-zA-Z]+\*?", "", line)
    out, depth = [], 0
    for i, ch in enumerate(line):
        if ch == "{" and (i == 0 or line[i - 1] != "\\"):
            depth += 1
        elif ch == "}" and (i == 0 or line[i - 1] != "\\"):
            if depth == 0:
                continue  # a closing brace with no opening one
            depth -= 1
        out.append(ch)
    return "".join(out) + "}" * depth


def make_word(tmp, latex, issues, paper):
    tpl = WORD_TEMPLATES[paper]
    if not tpl.exists():
        return None, [f"Word: the IEEE Word template {tpl.name} is missing. Upload it to the GitHub repository "
                      f"next to app.py, then reboot the app."]
    template_bytes = normalize_docx(tpl.read_bytes())
    ref_path = os.path.join(tmp, "ieee_reference.docx")
    with open(ref_path, "wb") as f:
        f.write(template_bytes)
    try:
        word_tex = os.path.join(tmp, "word.tex")
        with open(word_tex, "w", encoding="utf-8") as f:
            f.write(latex_for_word(latex))
        docx_path = os.path.join(tmp, "ieee_paper.docx")
        args = [f"--resource-path={tmp}", f"--reference-doc={ref_path}"]
        for attempt in range(8):
            try:
                pypandoc.convert_file(word_tex, "docx", outputfile=docx_path, extra_args=args)
                break
            except Exception as err:
                # badly formed LaTeX: repair the line Pandoc names (or, without a line, the title/author area)
                # and try again, so one broken line never stops the whole Word file
                if attempt == 7:
                    raise
                with open(word_tex, encoding="utf-8") as f:
                    t = f.read()
                message = str(err)
                if not re.search(r"line \d+, column \d+", message):
                    try:  # some pypandoc versions hide Pandoc's message: ask Pandoc for it
                        run = subprocess.run([pypandoc.get_pandoc_path(), word_tex, "-o", docx_path] + args,
                                             capture_output=True, text=True, encoding="utf-8", errors="replace",
                                             timeout=120)
                        message += run.stderr
                        if run.returncode == 0:
                            break
                    except Exception:
                        pass
                where = re.search(r"line (\d+), column (\d+)", message)
                if where:
                    lines = t.split("\n")
                    n = int(where.group(1)) - 1
                    if 0 <= n < len(lines):
                        lines[n] = repair_line(lines[n], aggressive=attempt >= 3)
                    t = "\n".join(lines)
                else:
                    t = re.sub(r"\\author\{|\\IEEEauthorblock[NA]\{", "{", t)
                    t = re.sub(r"\\and\b", "", t)
                    t = re.sub(r"\\begin\{(IEEE\w+)\}|\\end\{(IEEE\w+)\}", "", t)
                with open(word_tex, "w", encoding="utf-8") as f:
                    f.write(t)
        finish_word(docx_path, latex, issues, paper, template_bytes)
        with open(docx_path, "rb") as f:
            return f.read(), []
    except Exception as e:
        return None, [f"Word: {str(e)[-800:]}"]


def build_outputs(latex, names, images, issues, paper):
    """Make the PDF and Word files at the same time, with the figures in place."""
    with tempfile.TemporaryDirectory() as tmp:
        with open(os.path.join(tmp, "main.tex"), "w", encoding="utf-8") as f:
            f.write(latex)
        for name, (b, e) in zip(names, images):
            with open(os.path.join(tmp, name), "wb") as f:
                f.write(b)
        word_dir = os.path.join(tmp, "word")
        os.makedirs(word_dir)
        for name, (b, e) in zip(names, images):
            with open(os.path.join(word_dir, name), "wb") as f:
                f.write(b)
        with ThreadPoolExecutor(max_workers=2) as pool:
            pdf_job = pool.submit(make_pdf, tmp)
            word_job = pool.submit(make_word, word_dir, latex, issues, paper)
            pdf_bytes, pdf_problem = pdf_job.result()
            docx_bytes, word_problems = word_job.result()
    # The PDF is left clean: the IEEE check messages are comments in the Word file only, never in the PDF.
    problems = ([pdf_problem] if pdf_problem else []) + word_problems
    return pdf_bytes, docx_bytes, problems


# =============================================================================================
# 9b. Change report, reference gaps and the "Corrections needed" list for the author
# =============================================================================================
def parse_bib(bib):
    """BibTeX text -> {key: (type, {field: value})}."""
    out = {}
    starts = list(re.finditer(r"@(\w+)\s*\{\s*([^,\s]+)\s*,", bib or ""))
    for i, m in enumerate(starts):
        end = starts[i + 1].start() if i + 1 < len(starts) else len(bib)
        fields = {}
        for f in re.finditer(r"(\w+)\s*=\s*(\{(?:[^{}]|\{(?:[^{}]|\{[^{}]*\})*\})*\}|\"[^\"]*\"|\w+)", bib[m.end():end]):
            v = f.group(2)
            v = v[1:-1] if v[:1] in "{\"" else v
            fields[f.group(1).lower()] = re.sub(r"[{}\\]|\s+", lambda x: " " if x.group().isspace() else "", v).strip()
        out[m.group(2)] = (m.group(1).lower(), fields)
    return out


def reference_gaps(latex, bib):
    """Which references still need author input? Returns [(number, short description, [what is missing])]."""
    entries = parse_bib(bib)
    if not entries:
        return []
    body = split_doc(latex)[1]
    order = []
    for m in re.finditer(r"\\cite[a-zA-Z]*\*?(?:\[[^\]]*\])*\{([^}]*)\}", body):
        for k in m.group(1).split(","):
            k = k.strip()
            if k and k not in order:
                order.append(k)
    order += [k for k in entries if k not in order]  # listed but never cited: numbered last
    gaps = []
    for n, key in enumerate(order, 1):
        if key not in entries:
            continue
        kind, f = entries[key]
        has = lambda *names: any(f.get(x, "").strip() and not re.fullmatch(r"(?i)unknown|n\.?d\.?|anonymous|\?+", f.get(x, "").strip()) for x in names)
        miss = []
        if not has("author", "editor"):
            miss.append("author names")
        if not has("title"):
            miss.append("title")
        if not has("year", "date"):
            miss.append("year")
        if kind == "article":
            if not has("journal", "journaltitle"):
                miss.append("journal name")
            if not (has("volume") or has("pages") or has("doi") or has("eid") or has("number")):
                miss.append("volume and page numbers (or DOI)")
            elif has("volume") and not has("pages", "eid", "doi", "number"):
                miss.append("page numbers (or article number / DOI)")
        elif kind in ("inproceedings", "conference", "incollection", "inbook"):
            if not has("booktitle"):
                miss.append("conference or book title")
        elif kind == "book":
            if not has("publisher"):
                miss.append("publisher")
        elif kind in ("phdthesis", "mastersthesis", "techreport"):
            if not has("school", "institution"):
                miss.append("university or institution")
        elif kind in ("misc", "online", "electronic"):
            if not has("url", "howpublished", "doi", "note"):
                miss.append("web address (URL) or publisher")
        if miss:
            who = f.get("author", "").split(" and ")[0].split(",")[0].strip() or "unknown author"
            title = f.get("title", "").strip()
            short = f"{who} - \"{title[:70]}{'...' if len(title) > 70 else ''}\"" if title else who
            gaps.append((n, short, miss))
    return gaps


def change_report(orig_text, latex, bib, issues, fig_notes, sdg_added, wording=None, keep_wording=False,
                  pages=None, orig_pages=None):
    """What the tool changed, in checkable form. Returns [(heading, [lines])]."""
    done = []
    pre, body, tail = split_doc(latex)
    cites = citation_order_note(orig_text)
    d = []
    if cites:
        d.append(cites)
    else:
        d.append("Citations were already numbered in increasing order; no renumbering was needed.")
    n_ref = len(parse_bib(bib))
    if n_ref:
        d.append(f"{n_ref} references were written out as BibTeX entries and set with IEEEtran.bst (IEEE reference style).")
    done.append(("Citations and references", d))

    d = []
    n_fig = len(re.findall(r"\\begin\{figure\*?\}", body))
    n_wide = len(re.findall(r"\\begin\{figure\*\}", body))
    old_fig = len(re.findall(r"^\W*(?:Figure|Fig\.?)\s*\d+", orig_text, re.M | re.I))
    old_tab = len(re.findall(r"^\W*Table\s+(?:\d+|[IVX]+)\b", orig_text, re.M | re.I))
    n_tab = len(re.findall(r"\\begin\{table\*?\}", body))
    if n_fig:
        d.append(f"{n_fig} figure(s) placed with IEEE captions (\"Fig. 1.\", \"Fig. 2.\", ...)"
                 + (f"; {old_fig} caption(s) in your file were rewritten to this style." if old_fig else "."))
    if n_wide:
        d.append(f"{n_wide} figure(s) were set across both columns so they stay readable.")
    if n_tab:
        d.append(f"{n_tab} table(s) set with IEEE captions above the table (TABLE I, TABLE II, ...)"
                 + (f"; {old_tab} caption(s) in your file were rewritten." if old_tab else "."))
    d += [str(n) for n in fig_notes]
    if d:
        done.append(("Figures and tables", d))

    secs = re.findall(r"\\section\*?\{([^}]*)\}", body)
    d = []
    if secs:
        d.append("Sections numbered with Roman numerals: " + "; ".join(f"{roman(i + 1)}. {s.upper()}" for i, s in enumerate(secs)) + ".")
    authors = parse_authors(latex)
    if authors:
        d.append(f"Author block arranged in the IEEE layout for {len(authors)} author(s), at most 3 per row.")
    d.append("The paper was typeset in IEEE's official conference LaTeX class and Word template.")
    if pages:
        d.append(f"The formatted paper is {pages} page(s) long" + (f" (your original PDF had {orig_pages})." if orig_pages else "."))
    if sdg_added:
        d.append("Added at the author's choice: " + ", ".join(f"SDG {n} ({SDG_NAMES.get(n, '')})" for n in sdg_added) + ".")
    done.append(("Structure and layout", d))
    if wording and wording["total"]:
        pct = 100 * wording["same"] / wording["total"]
        d = [f"{wording['same']} of {wording['total']} sentences ({pct:.0f}%) are word for word the same as in your file."
             + (" Format-only mode was on." if keep_wording else "")]
        if wording["n_changed"]:
            d.append(f"{wording['n_changed']} sentence(s) differ (citations, numbers or symbols can also make a sentence differ). Examples:")
            d += ["   \"" + c[:140] + ("..." if len(c) > 140 else "") + "\"" for c in wording["changed"][:5]]
        done.insert(0, ("Wording check (did the tool change your text?)", d))
    flagged = [t for k, n, t in issues if k == "auth"]
    if flagged:
        done.append(("Affiliations (flagged, not changed - the tool cannot know the correct details)", flagged))
    return done


def corrections_text(title, issues, gaps, cites_note=None):
    """A plain-language message the staff can paste into an e-mail to the author."""
    asks = []
    for kind, num, text in issues:
        if kind == "gen" and "IEEEtran.bst" in text:
            continue
        asks.append(text.strip())
    ref_asks = [f"Reference [{n}] ({short}): please send the {', '.join(miss)}." for n, short, miss in gaps]
    lines = ["Dear Author,", "",
             f"Thank you for your submission{' \"' + title + '\"' if title else ''}. We formatted your paper in the IEEE "
             "conference template. Before we can finalise it, please help us with the following:", ""]
    i = 1
    for a in asks:
        lines.append(f"{i}. {a}"); i += 1
    if ref_asks:
        lines += ["", "References that are incomplete:"]
        for a in ref_asks:
            lines.append(f"{i}. {a}"); i += 1
    if cites_note:
        lines += ["", f"Please also check: {cites_note}"]
    if i == 1:
        lines.append("No corrections are needed from you. Thank you!")
    else:
        lines += ["", "Please reply with the corrected details (or a revised file) and we will update the paper.", ""]
    lines += ["Best regards,", "Publication team"]
    return "\n".join(lines)


def report_html(title, filename, sections, asks, gaps, formatted_by="", when=""):
    """One printable page: what was changed, and what the author still has to do."""
    esc = html.escape
    h = ["<!doctype html><html><head><meta charset='utf-8'><title>Change report</title><style>"
         "body{font:14px/1.5 Arial,sans-serif;max-width:800px;margin:24px auto;padding:0 16px;color:#1c2430}"
         "h1{font-size:20px;margin:0}h2{font-size:15px;margin:20px 0 6px;border-bottom:1px solid #ccd}"
         "li{margin:3px 0}.todo{background:#fff4d6;padding:6px 10px;border-radius:6px;margin:4px 0;list-style:none}"
         "small{color:#5b6675}@media print{body{margin:0}}</style></head><body>",
         f"<h1>Change report</h1><small>{esc(title or filename)} &middot; source file: {esc(filename)}"
         + (f" &middot; formatted by: {esc(formatted_by)}" if formatted_by else "")
         + (f" &middot; {esc(when)}" if when else "") + "</small>"]
    for head, lines in sections:
        h.append(f"<h2>{esc(head)}</h2><ul>" + "".join(f"<li>{esc(l)}</li>" for l in lines) + "</ul>")
    h.append("<h2>Needs the author's attention</h2>")
    todo = [t for k, n, t in asks] + [f"Reference [{n}] ({s}): missing {', '.join(m)}." for n, s, m in gaps]
    h.append("<ul>" + "".join(f"<li class='todo'>{esc(t)}</li>" for t in todo) + "</ul>" if todo else "<p>Nothing outstanding.</p>")
    h.append("</body></html>")
    return "".join(h)


# =============================================================================================
# 9c. Quality checks on the paper itself, wording check, and the before/after preview
# =============================================================================================
ABBR_SKIP = set("IEEE USA UK US EU UN PDF URL DOI ID OK TV CPU GPU RAM PC DC AC MATLAB LaTeX SDG SDGs HTTP HTTPS "
                "WWW WiFi iOS GitHub YouTube PhD MSc BSc MBA ISBN ISSN".split())
SMALL_WORDS = {"of", "and", "the", "for", "in", "on", "to", "a", "an", "with", "by", "at", "from", "as"}


def plain_text(latex, keep_tables=False):
    """The readable text of the paper body (no title block, headings, math, citations, tables, bibliography)."""
    body = split_doc(latex)[1]
    i = body.find("\\maketitle")
    t = body[i + 10:] if i >= 0 else body
    t = re.sub(r"(?<!\\)%.*", " ", t)
    t = re.sub(r"\\begin\{(thebibliography|IEEEkeywords)\}.*?\\end\{\1\}", " ", t, flags=re.S)
    t = re.sub(r"\\begin\{(equation|align)\*?\}.*?\\end\{\1\*?\}", " ", t, flags=re.S)
    if not keep_tables:
        t = re.sub(r"\\begin\{(tabular|adjustbox)\*?\}.*?\\end\{\1\*?\}", " ", t, flags=re.S)
    t = re.sub(r"\\(?:sub)*section\*?\{[^}]*\}", " ", t)
    t = re.sub(r"\\(?:cite|ref|eqref|autoref|cref|label|url|bibliography\w*|includegraphics)\*?(?:\[[^\]]*\])?\{[^}]*\}", " ", t)
    t = re.sub(r"\$[^$]*\$|\\\(.*?\\\)", " ", t)
    t = re.sub(r"\\[a-zA-Z]+\*?", " ", t)
    return re.sub(r"[{}\\]", " ", t)


def abbr_norm(w):
    return w[:-1] if len(w) > 2 and w.endswith("s") and w[-2].isupper() else w


def initials_ok(abbr, words):
    a = re.sub(r"[^A-Za-z]", "", abbr).lower()
    ws = [w for w in re.split(r"[\s\-/]+", " ".join(words)) if w]
    ini = "".join(w[0].lower() for w in ws[-(len(a) + 3):])
    it = iter(ini)
    return len(a) >= 2 and all(c in it for c in a)


def abbr_scan(t):
    """Abbreviation definitions and uses in a plain text: (defs, definition positions, uses)."""
    defs, def_pos = {}, set()
    for m in re.finditer(r"((?:[A-Za-z][\w\-]*[\s,]+){1,9})\(([A-Za-z]*[A-Z][A-Za-z0-9]*[A-Z]s?)\)", t):
        ab = abbr_norm(m.group(2))
        if initials_ok(ab, m.group(1).split()):
            defs.setdefault(ab, []).append(m.start(2)); def_pos.add(m.start(2))
    for m in re.finditer(r"\b([A-Za-z]*[A-Z][A-Za-z0-9]*[A-Z]s?)\s*\(([A-Za-z][\w\-\s,]{4,90})\)", t):
        ab = abbr_norm(m.group(1))
        if initials_ok(ab, m.group(2).split()):
            defs.setdefault(ab, []).append(m.start(1)); def_pos.add(m.start(1))
    uses = {}
    for m in re.finditer(r"\b[A-Z][A-Za-z0-9]{1,9}\b", t):
        w = abbr_norm(m.group(0))
        if (sum(c.isupper() for c in w) < 2 or w in ABBR_SKIP or re.fullmatch(r"[IVXLCDM]+", w)
                or re.fullmatch(r"[kMGTm\u00b5]?(Hz|bps|B|Wh|W|V|A|Pa)|dB[mi]?|Ph[DM]?", w)
                or re.fullmatch(r"[A-Z][a-z]+[A-Z][a-z]+", w) and w not in defs):
            continue
        uses.setdefault(w, []).append(m.start())
    return defs, def_pos, uses


def check_abbreviations(latex):
    t = plain_text(latex)
    defs, def_pos, uses = abbr_scan(t)
    never, before, twice, unused = [], [], [], []
    for w, pos in uses.items():
        d = defs.get(w, [])
        free = [p for p in pos if p not in def_pos]
        if not d and len(pos) >= 2:
            never.append(f"{w} ({len(pos)}x)")
        if d and free and free[0] < min(d):
            before.append(w)
        if len(d) >= 2:
            twice.append(w)
        if d and not free:
            unused.append(w)
    out = []
    cut = lambda L: ", ".join(L[:10]) + (f" and {len(L) - 10} more" if len(L) > 10 else "")
    if never:
        out.append(("gen", 0, f"Abbreviation(s) used but never defined: {cut(never)}. IEEE: define each abbreviation the "
                              f"first time it is used, e.g. \"Internet of Things (IoT)\"."))
    if before:
        out.append(("gen", 0, f"Abbreviation(s) used before they are defined: {cut(before)}. Move the definition to the first use."))
    if twice:
        out.append(("gen", 0, f"Abbreviation(s) defined more than once: {cut(twice)}. Define each one only once (the abstract may repeat it)."))
    if unused:
        out.append(("gen", 0, f"Abbreviation(s) defined but never used again: {cut(unused)}. Either use the short form or remove the definition."))
    return out


UNIT_RE = (r"(?:ms|\u00b5s|ns|kHz|MHz|GHz|THz|Hz|kbps|Mbps|Gbps|bps|kB|MB|GB|TB|KB|mW|kW|MW|dBm|dB|mV|kV|mA|mAh|kWh|MWh|"
           r"km|cm|mm|nm|\u00b5m|kg|mg|rpm|ppm|fps|\u00b0C|\u00b0F|min)")


def check_units_numbers(latex):
    body = re.sub(r"(?<!\\)%.*", "", split_doc(latex)[1])
    body = re.sub(r"\\begin\{thebibliography\}.*?\\end\{thebibliography\}", " ", body, flags=re.S)
    out = []
    gap, nogap = [], []
    for m in re.finditer(r"(?<![\w.])(\d+(?:[.,]\d+)?)(\s|~|\\,|\\ |\;)?(" + UNIT_RE + r")(?![A-Za-z])", body):
        (gap if m.group(2) else nogap).append(f"{m.group(1)}{' ' if m.group(2) else ''}{m.group(3)}")
    if nogap:
        mix = f" Both styles appear (e.g. \"{gap[0]}\" and \"{nogap[0]}\")." if gap else ""
        out.append(("gen", 0, f"{len(nogap)} number(s) are written with no space before the unit, e.g. \"{nogap[0]}\"."
                              f"{mix} IEEE: leave a space between a number and its unit (\"10 ms\")."))
    pct_sym = re.findall(r"\d\s*\\?%", body)
    pct_word = re.findall(r"\d\s*(?:percent|per cent)\b", body, re.I)
    if pct_sym and pct_word:
        out.append(("gen", 0, f"Percentages are written both as \"5%\" ({len(pct_sym)}x) and \"5 percent\" ({len(pct_word)}x). Use one style."))
    if len({bool(re.search(r"\d\s+\\?%", x)) for x in pct_sym}) > 1:
        out.append(("gen", 0, "Percentages are written both with a space (\"5 %\") and without (\"5%\"). Use \"5%\"."))
    # decimal places in each table column
    for n, tm in enumerate(re.finditer(r"\\begin\{table\*?\}(.*?)\\end\{table\*?\}", body, re.S), 1):
        tab = re.search(r"\\begin\{tabular\}\{[^}]*\}(.*?)\\end\{tabular\}", tm.group(1), re.S)
        if not tab:
            continue
        rows = [r for r in re.split(r"\\\\", tab.group(1))]
        cols = {}
        for r in rows:
            r = re.sub(r"\\(hline|midrule|toprule|bottomrule|cline\{[^}]*\})", "", r)
            for j, c in enumerate(r.split("&")):
                c = re.sub(r"\\[a-zA-Z]+\*?|[{}$]", "", c).strip()
                if re.fullmatch(r"-?\d+(?:\.(\d+))?", c):
                    cols.setdefault(j, []).append(len(c.split(".")[1]) if "." in c else 0)
        for j, ds in sorted(cols.items()):
            if len(ds) >= 3 and len(set(ds)) > 1:
                out.append(("tab", n, f"Table {roman(n)}, column {j + 1}: the numbers use different numbers of decimal places "
                                      f"({', '.join(str(x) for x in sorted(set(ds)))}). Use the same number of decimals in a column."))
    return out


def check_equation_refs(latex):
    body = re.sub(r"(?<!\\)%.*", "", split_doc(latex)[1])
    out = []
    for n, m in enumerate(re.finditer(r"\\begin\{(equation|align)\}(.*?)\\end\{\1\}", body, re.S), 1):
        labs = re.findall(r"\\label\{([^}]*)\}", m.group(2))
        if labs:
            used = any(re.search(r"\\(?:eq|auto|c)?ref\{" + re.escape(l) + r"\}", body[:m.start()] + body[m.end():]) for l in labs)
            if not used:
                out.append(("eq", n, f"Equation ({n}) is never mentioned in the text. Refer to every numbered equation, e.g. \"as in (\\ref{{...}})\"."))
    pref = bare = 0
    for m in re.finditer(r"\\eqref\{|\(\\ref\{[^}]*\}\)", body):
        before = body[max(0, m.start() - 14):m.start()]
        if re.search(r"(Eqs?\.|Eqn\.|[Ee]quations?)\s*~?\s*$", before):
            pref += 1
        else:
            bare += 1
    if pref and bare:
        out.append(("gen", 0, f"Equations are cited in two styles: \"Eq. (n)\" ({pref}x) and \"(n)\" ({bare}x). IEEE uses \"(n)\" only, "
                              f"except \"Eq. (n)\" at the start of a sentence."))
    return out


def check_sections(latex):
    body = re.sub(r"(?<!\\)%.*", "", split_doc(latex)[1])
    out = []
    secs = list(re.finditer(r"\\section(\*?)\{([^}]*)\}", body))
    subs = list(re.finditer(r"\\(?:sub)+section\*?\{([^}]*)\}", body))
    seen = {}
    for m in secs + subs:
        key = re.sub(r"\W+", " ", m.group(m.lastindex)).strip().lower()
        seen.setdefault(key, []).append(m.group(m.lastindex))
    for key, v in seen.items():
        if key and len(v) > 1:
            out.append(("gen", 0, f"The heading \"{v[0]}\" appears {len(v)} times. Give each section a different heading, or merge them."))
    for i, m in enumerate(secs):
        name = m.group(2)
        end = secs[i + 1].start() if i + 1 < len(secs) else len(body)
        chunk = body[m.end():end]
        chunk = re.split(r"\\bibliographystyle|\\begin\{thebibliography\}|\\end\{document\}", chunk)[0]
        if re.search(r"acknowledg|appendi|funding|biograph", name, re.I) or re.search(r"\\begin\{(figure|table)", chunk):
            continue
        n = len(re.findall(r"[A-Za-z]{2,}", plain_text("\\begin{document}\\maketitle" + chunk + "\\end{document}")))
        if 0 < n < 40:
            out.append(("gen", 0, f"The section \"{name}\" has only {n} words. A section this short should be merged into another "
                                  f"section or expanded."))
    return out


FUND_RE = (r"\b(?:grant|grants|funded|funding|supported by|sponsor(?:ed|ship)?|fellowship|scholarship|"
           r"project (?:no|number)|award (?:no|number)|financial support)\b")
NOFUND_RE = r"\b(?:no (?:specific )?(?:funding|grant)|did not receive (?:any )?(?:specific )?(?:funding|grant)|received no (?:specific )?funding)\b"


def check_acknowledgment(latex):
    body = re.sub(r"(?<!\\)%.*", "", split_doc(latex)[1])
    body = re.split(r"\\begin\{thebibliography\}|\\bibliographystyle", body)[0]
    out = []
    ack = re.search(r"\\section\*?\{\s*(?:Acknowledg\w*|Funding)[^}]*\}(.*?)(?=\\section|\\bibliographystyle|\\end\{document\}|$)", body, re.S | re.I)
    thanks = " ".join(re.findall(r"\\thanks\{([^}]*)\}", body))
    ack_text = re.sub(r"\\[a-zA-Z]+\*?|[{}]", " ", ack.group(1)) if ack else ""
    rest = body.replace(ack.group(0), " ") if ack else body
    rest_plain = plain_text("\\begin{document}\\maketitle" + rest + "\\end{document}")
    mention = re.search(FUND_RE, rest_plain, re.I)
    if mention and not ack and not re.search(FUND_RE, thanks, re.I):
        s = rest_plain[max(0, mention.start() - 40):mention.end() + 60].strip()
        out.append(("gen", 0, f"The paper mentions funding or a grant (\"...{re.sub(chr(10), ' ', s)}...\") but has no Acknowledgment "
                              f"section. IEEE: put the funding statement and thanks in an unnumbered \"Acknowledgment\" section."))
    if ack:
        words = re.findall(r"[A-Za-z]{2,}", ack_text)
        if len(words) < 3 or re.fullmatch(r"\W*(none|n/?a|nil|not applicable|to be added)\W*", ack_text.strip(), re.I):
            out.append(("gen", 0, "The Acknowledgment section is empty or only a placeholder. Add the thanks and funding details, "
                                  "or remove the section."))
        elif re.search(FUND_RE, ack_text, re.I) and re.search(NOFUND_RE, rest_plain, re.I):
            out.append(("gen", 0, "The Acknowledgment names a grant or sponsor, but the paper also says it received no funding. "
                                  "Please make these two statements agree."))
    return out



def abstract_of(latex):
    m = re.search(r"\\begin\{abstract\}(.*?)\\end\{abstract\}", latex, re.S)
    return re.sub(r"(?<!\\)%.*", "", m.group(1)) if m else ""


def check_abstract_rules(latex):
    out = []
    ab = abstract_of(latex)
    if ab.strip():
        if re.search(r"\\cite\w*\{|\[\s*\d+(?:\s*[-,\u2013]\s*\d+)*\s*\]", ab):
            out.append(("gen", 0, "The abstract contains a citation. IEEE: do not cite references in the abstract."))
        if re.search(r"\$|\\begin\{(?:equation|align)|\\\[|\\\(", ab):
            out.append(("gen", 0, "The abstract contains an equation or mathematical symbols. IEEE: avoid equations and symbols in the abstract."))
        if re.search(r"\\footnote|\\thanks", ab):
            out.append(("gen", 0, "The abstract contains a footnote. IEEE: no footnotes in the abstract."))
        clean = re.sub(r"\\[a-zA-Z]+\*?|[{}$]", " ", ab)
        n = len(re.findall(r"[A-Za-z0-9][\w'\-]*", clean))
        if n < 150 or n > 250:
            out.append(("gen", 0, f"The abstract is about {n} words. IEEE recommends 150-250 words."))
        defs, _, uses = abbr_scan(plain_text("\\begin{document}\\maketitle" + ab + "\\end{document}"))
        und = [w for w in uses if w not in defs]
        if und:
            out.append(("gen", 0, f"Abbreviation(s) in the abstract that are not defined there: {', '.join(sorted(und)[:10])}. "
                                  f"IEEE: define each abbreviation in the abstract (it is read on its own), or avoid it."))
    kw = re.search(r"\\begin\{IEEEkeywords\}(.*?)\\end\{IEEEkeywords\}", latex, re.S)
    if kw:
        items = [k.strip() for k in re.split(r"[,;]", re.sub(r"\\[a-zA-Z]+\*?|[{}]", " ", kw.group(1))) if k.strip()]
        if items and not 3 <= len(items) <= 5:
            out.append(("gen", 0, f"The paper has {len(items)} keywords. IEEE asks for about 3 to 5 keywords (Index Terms)."))
    elif ab.strip():
        out.append(("gen", 0, "The paper has no keywords (Index Terms). IEEE asks for about 3 to 5."))
    return out


def check_informal(latex):
    t = plain_text(latex)
    t = re.sub(r"\u2019", "'", t)
    out = []
    contr = re.findall(r"\b(?:\w+n't|(?:it|that|there|what|let|he|she|here|who)'s|(?:I|we|they|you)'(?:m|re|ve|ll|d))\b", t, re.I)
    if contr:
        out.append(("gen", 0, f"Contractions are informal: {', '.join(dict.fromkeys(c.lower() for c in contr[:6]))}. "
                              f"Write them out (\"do not\", \"it is\") in a technical paper."))
    amp = re.findall(r"\w\s+&\s+\w", t)
    if amp:
        out.append(("gen", 0, f"\"&\" is used in running text ({len(amp)}x, e.g. \"{amp[0]}\"). Write \"and\" in the text."))
    etc = len(re.findall(r"\betc\b\.?", t, re.I))
    if etc:
        out.append(("gen", 0, f"\"etc.\" is used {etc} time(s). In formal writing name the items or write \"and so on\"; "
                              f"never end a list that starts with \"such as\" with \"etc.\""))
    start = re.findall(r"(?:^|[.!?]\s+)(?:e\.g\.|i\.e\.)", t, re.I)
    if start:
        out.append(("gen", 0, "\"e.g.\" or \"i.e.\" starts a sentence. Write \"For example,\" or \"That is,\" there; "
                              "elsewhere use them inside parentheses, followed by a comma."))
    casual = re.findall(r"\b(?:a lot of|lots of|kind of|sort of|gonna|wanna|stuff|really good|pretty good)\b", t, re.I)
    if casual:
        out.append(("gen", 0, f"Informal wording: {', '.join(dict.fromkeys(c.lower() for c in casual[:6]))}. Use a more formal word."))
    return out


DOI_RE = r"^10\.\d{4,9}/\S+$"


def check_dois(latex, bib):
    """DOI format only (no internet): the DOI field should hold just 10.xxxx/yyyy."""
    out = []
    entries = parse_bib(bib)
    if not entries:
        return out
    body = split_doc(latex)[1]
    order = []
    for m in re.finditer(r"\\cite[a-zA-Z]*\*?(?:\[[^\]]*\])*\{([^}]*)\}", body):
        for k in m.group(1).split(","):
            if k.strip() and k.strip() not in order:
                order.append(k.strip())
    order += [k for k in entries if k not in order]
    seen = {}
    for n, key in enumerate(order, 1):
        if key not in entries:
            continue
        doi = entries[key][1].get("doi", "").strip()
        if not doi:
            continue
        if re.search(r"^(?:https?://|doi\.org|dx\.doi|doi:)", doi, re.I):
            out.append(("ref", n, f"Reference [{n}]: write the DOI only as 10.xxxx/yyyy, without \"https://doi.org/\" or \"doi:\" "
                                  f"(the reference style adds \"doi:\" itself). Found: {doi[:60]}"))
        elif not re.fullmatch(DOI_RE, doi) or re.search(r"[.,;)]$", doi):
            out.append(("ref", n, f"Reference [{n}]: the DOI \"{doi[:60]}\" is not in the standard form 10.xxxx/yyyy. Please check it."))
        else:
            low = doi.lower()
            if low in seen:
                out.append(("ref", n, f"Reference [{n}] has the same DOI as reference [{seen[low]}]. One of them may be a duplicate."))
            seen[low] = n
    return out


COLOUR_PHRASE = (r"\b(red|blue|green|orange|yellow|purple|pink|brown|cyan|magenta)\s+"
                 r"(line|lines|curve|curves|bar|bars|dot|dots|area|region|box|arrow|arrows|marker|markers|trace|solid line|dashed line)\b")


def check_colour_figures(images, latex=""):
    """Will the figures still be readable in black and white (grayscale print)?"""
    out = []
    for i, (b, e) in enumerate(images, 1):
        try:
            im = Image.open(io.BytesIO(b)).convert("RGB")
            im.thumbnail((220, 220))
            px = list(im.getdata())
        except Exception:
            continue
        col = [p for p in px if max(p) - min(p) >= 60 and min(p) < 235]
        if len(col) < 0.02 * len(px):
            continue  # already gray / black and white
        cnt = Counter((p[0] // 32, p[1] // 32, p[2] // 32) for p in col)
        top = [c for c, n in cnt.most_common(8) if n >= 0.08 * len(col)]
        lum = lambda c: 0.299 * (c[0] * 32 + 16) + 0.587 * (c[1] * 32 + 16) + 0.114 * (c[2] * 32 + 16)
        dist = lambda a, c: sum(((a[k] - c[k]) * 32) ** 2 for k in range(3)) ** 0.5
        pairs = [(a, c) for j, a in enumerate(top) for c in top[j + 1:] if dist(a, c) > 90 and abs(lum(a) - lum(c)) < 28]
        if pairs:
            out.append(("gen", 0, f"Figure image {i} uses colours that look almost the same in black and white. If it is printed "
                                  f"in grayscale, readers cannot tell those parts apart. Add different line styles, markers or "
                                  f"labels, or use colours of clearly different darkness."))
    if latex:
        t = plain_text(latex, keep_tables=True) + " " + " ".join(re.findall(r"\\caption\{([^}]*)\}", latex))
        hits = re.findall(COLOUR_PHRASE, t, re.I)
        if hits:
            ex = " ".join(hits[0])
            out.append(("gen", 0, f"The text identifies parts of figures by colour only (e.g. \"{ex}\"). In a grayscale print the reader "
                                  f"cannot tell them apart; also name them by line style or marker (\"the dashed line\")."))
    return out


def quality_checks(latex, bib=""):
    out = []
    for fn in (check_abbreviations, check_units_numbers, check_equation_refs, check_sections, check_acknowledgment,
               check_abstract_rules, check_informal, lambda x: check_dois(x, bib)):
        try:
            out += fn(latex)
        except Exception:
            pass  # a quality check must never stop the formatting
    return out


# ---- wording check: did the formatting keep the author's sentences word for word?
def words_norm(s):
    s = re.sub(r"\{fig\d+\.\w+\}|\\includegraphics\S*", " ", s)
    s = re.sub(r"\[\s*\d+(?:\s*[-,\u2013]\s*\d+)*\s*\]|\([A-Z][A-Za-z'\-]+(?: et al\.?)?(?: and [A-Z][a-z]+)?,? (?:19|20)\d{2}[a-z]?\)", " ", s)
    s = re.sub(r"\\(?:cite|ref|eqref|label)\*?\{[^}]*\}", " ", s)
    s = re.sub(r"\$[^$]*\$", " ", s)
    s = re.sub(r"\\[a-zA-Z]+\*?", " ", s)
    return re.sub(r"[^a-z0-9]+", " ", s.lower()).strip()


def wording_check(orig_text, latex):
    """Share of the author's sentences that are word-for-word identical in the formatted paper."""
    out_norm = " " + words_norm(plain_text(latex, keep_tables=True) + " " + " ".join(re.findall(r"\\caption\{([^}]*)\}", latex))) + " "
    body = orig_text
    m = None
    for m in re.finditer(r"(?im)^\W*(?:references|bibliography)\W*$", body):
        pass
    if m and m.start() > len(body) * 0.4:
        body = body[:m.start()]
    sents = [s for s in re.split(r"(?<=[.!?])\s+|\n+", body) if len(re.findall(r"[A-Za-z]{2,}", s)) >= 6]
    same, changed = 0, []
    for s in sents:
        n = words_norm(s)
        if len(n.split()) < 5:
            continue
        if " " + n + " " in out_norm:
            same += 1
        else:
            changed.append(s.strip())
    total = same + len(changed)
    return {"total": total, "same": same, "changed": changed[:8], "n_changed": len(changed)}


KEEP_WORDING_RULES = r"""

=== FORMAT-ONLY MODE (this overrides anything above that would change the author's text) ===
The author asked that NOTHING of their wording is changed. Therefore:
- Copy every sentence of the paper word for word. Do NOT rewrite, paraphrase, shorten, expand, correct grammar or
  spelling, replace words, merge or split sentences, or move text to a different section.
- Keep the order of the paper's text exactly as given.
- You may ONLY change the form: LaTeX structure, section numbering, heading and caption labels (Fig. N., TABLE I),
  citation markers (turn them into \cite{...}), equation numbering, the reference list, the title in Title Case, the
  author block, and removal of page numbers, headers and footers.
- If you think a sentence is wrong or unclear, leave it exactly as written and add a line "% CHECK: <short note>".
"""


# ---- before/after page preview
def render_pages(pdf_bytes, zoom=1.1, max_pages=12):
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    pages = [p.get_pixmap(matrix=fitz.Matrix(zoom, zoom)).tobytes("png") for i, p in zip(range(max_pages), doc)]
    doc.close()
    return pages


def original_as_pdf(data, filename):
    """The author's original as a PDF for the preview (a Word file is converted when LibreOffice is available)."""
    if filename.lower().endswith(".pdf"):
        return data
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        return None
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "original.docx")
        with open(src, "wb") as f:
            f.write(data)
        try:
            subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", tmp, src], capture_output=True,
                           timeout=120, env=dict(os.environ, HOME=tmp))
            with open(os.path.join(tmp, "original.pdf"), "rb") as f:
                return f.read()
        except Exception:
            return None


# =============================================================================================
# 10. The app
# =============================================================================================
st.set_page_config(page_title="Free IEEE Paper Formatter", page_icon="📄")
st.title("Free IEEE Paper Formatter")
st.write("Upload an unformatted paper with figures and get it back in IEEE conference format "
         "as LaTeX, Word and PDF, built on the official IEEE conference templates.")
missing_files = [p.name for p in (WORD_TEMPLATES["letter"], WORD_TEMPLATES["a4"], IEEETRAN_CLS, IEEETRAN_BST,
                                  IEEE_ABRV_BIB) if not p.exists()]
if missing_files:
    st.warning("Setup: these files are missing from your GitHub repository (they must sit next to app.py, with "
               "exactly these names): " + ", ".join(missing_files) + ". Upload them, then reboot the app.")
if shutil.which("pdflatex") is None or not package_installed("algorithmic"):
    st.warning("Setup: LaTeX on the server is missing or incomplete, so the PDF may fail. Check that packages.txt "
               "in GitHub lists texlive-latex-base, texlive-latex-recommended, texlive-latex-extra, "
               "texlive-fonts-recommended, texlive-science and texlive-publishers (one per line), then reboot the app.")

def login_configured():
    """True when the app owner has added the [auth] block (Google sign-in) to the Streamlit secrets."""
    try:
        return hasattr(st, "login") and "auth" in st.secrets and bool(st.secrets["auth"].get("client_id"))
    except Exception:
        return False


def signed_in_email():
    """The e-mail Google verified for this visitor, or '' when sign-in is not set up / not finished."""
    try:
        if getattr(st.user, "is_logged_in", False):
            return str(getattr(st.user, "email", "") or "").strip().lower()
    except Exception:
        pass
    return ""


USER_EMAIL = ""
if login_configured():
    if not getattr(st.user, "is_logged_in", False):
        st.info("Please sign in with your Google account. The e-mail Google confirms is written into each change "
                "report, so everyone can see who formatted a paper. Nothing else from your account is used.")
        st.button("Log in with Google", on_click=st.login, type="primary")
        st.stop()
    USER_EMAIL = signed_in_email()
    if not USER_EMAIL:
        st.error("You are signed in, but Google did not share an e-mail address. Log out and sign in again, "
                 "and allow the e-mail permission.")
    top = st.columns([4, 1])
    top[0].caption(f"Signed in as **{USER_EMAIL or 'unknown'}**")
    top[1].button("Log out", on_click=st.logout)
else:
    st.caption("Sign-in is not switched on, so the e-mail of the person who formats a paper is not recorded. "
               "(Owner: add the [auth] block to the app's Secrets to turn it on.)")

MAX_PAPERS = 5
uploaded_files = st.file_uploader("Upload your paper(s) - up to 5 at once", type=["docx", "pdf"],
                                  accept_multiple_files=True)
if len(uploaded_files) > MAX_PAPERS:
    st.warning(f"You added {len(uploaded_files)} files. Only the first {MAX_PAPERS} will be formatted; "
               f"remove the extra ones or run them in a second round.")
    uploaded_files = uploaded_files[:MAX_PAPERS]
c1, c2 = st.columns(2)
paper_choice = c1.radio("Paper size", ["US Letter (IEEE default)", "A4"],
                        help="Most IEEE conferences use US Letter. Choose A4 only if your conference asks for it.")
speed = c2.radio("Speed", ["Fast (recommended)", "Best quality (slower)"],
                 help="Fast uses Gemini's quickest models. Best quality uses larger models and takes longer.")
paper = "a4" if paper_choice == "A4" else "letter"
keep_wording = st.checkbox("Format only - keep my wording exactly as written",
                           help="The tool will not rewrite, shorten or correct any sentence; it only changes the layout, "
                                "numbering, citations and references. The change report shows how many of your sentences "
                                "are word for word the same.")


@st.cache_resource
def usage_counter():
    """Shared by all visitors until the app restarts. Holds only numbers - never a title or any text of a paper."""
    return {"lock": threading.Lock(), "papers": 0, "pages": 0, "per_paper": []}


def count_pages(pdf_bytes):
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        n = doc.page_count
        doc.close()
        return n
    except Exception:
        return None


def process_paper(filename, data, fast, paper, keep_wording=False):
    """Format one paper and return everything needed to show and download it."""
    clock = [time.time()]

    def took():
        now = time.time()
        spent, clock[0] = now - clock[0], now
        return f"({spent:.0f} s)"

    st.write("1/4 Reading the paper and its figures")
    if filename.lower().endswith(".docx"):
        text, images = read_docx(data)
    else:
        text, images = read_pdf(data)
    images = [normalize_figure(b, e) for b, e in images if e in MIME]  # PNG and JPEG only, sensible size and colours
    st.caption(f"Read {len(text.split()):,} words and {len(images)} figures {took()}")

    st.write("2/4 Checking figure quality")
    fixed, fig_notes = [], []
    trimmed = []
    for i, (b, e) in enumerate(images):
        nb, ne, note = crop_margins(b, e, i + 1)
        trimmed.append((nb, ne))
        if note:
            fig_notes.append(note)
    images = trimmed
    text_frac = []  # letter height / image width, measured on the original image (before sharpening)
    for b, e in images:
        try:
            px = figure_text_px(b)
            text_frac.append(px / Image.open(io.BytesIO(b)).size[0] if px else None)
        except Exception:
            text_frac.append(None)
    for i, (b, e) in enumerate(images):
        nb, ne, note = enhance_figure(b, e, i + 1)
        fixed.append((nb, ne))
        if note:
            fig_notes.append(note)
    images = fixed
    names = [f"fig{i + 1}.{e}" for i, (b, e) in enumerate(images)]
    prompt = PROMPT.replace("FIGLIST", ", ".join(names) or "none") + (KEEP_WORDING_RULES if keep_wording else "")
    for i, name in enumerate(names):  # each image keeps its place in the text
        text = text.replace("{" + FIG_MARK.format(i + 1) + "}", "{" + name + "}")
    st.caption(f"Figures checked {took()}")

    st.write("3/4 Formatting with Gemini (the longest step)")
    live = st.empty()
    contents = [prompt + text]
    contents += [types.Part.from_bytes(data=small_copy(b), mime_type="image/jpeg") for b, e in images]
    answer = ask_gemini(contents, lambda n: live.caption(f"Written so far: about {n // 5:,} words"), fast)
    live.caption(f"Gemini finished {took()}")
    fig_sizes = {}
    for name, (b, e) in zip(names, images):
        try:
            w, h = Image.open(io.BytesIO(b)).size
            frac = text_frac[names.index(name)]
            fig_sizes[name] = (w, h, frac * w if frac else None)
        except Exception:
            pass
    latex, issues, bib = prepare_latex(answer, paper, fig_sizes, names)
    _, sdgs = extract_sdg(answer)
    cite_note = citation_order_note(text)
    if cite_note:
        issues.insert(0, ("gen", 0, cite_note))
    for i, name in enumerate(names):
        if name not in latex:
            issues.append(("gen", 0, f"Figure image {i + 1} of your paper ({name}) is not in the formatted "
                                     f"paper. Please check that no figure is missing."))

    try:
        issues += check_colour_figures(images, latex)
    except Exception:
        pass
    wording = wording_check(text, latex)
    if keep_wording and wording["total"] and wording["same"] / wording["total"] < 0.9:
        issues.append(("gen", 0, f"Format-only mode: {wording['n_changed']} of {wording['total']} sentences are not word for word "
                                 f"the same as in your file. See the change report for examples and please check them."))
    st.write("4/4 Making the PDF and Word files")
    pdf_bytes, docx_bytes, problems = build_outputs(latex, names, images, issues, paper)
    st.caption(f"Files made {took()}")
    pages = count_pages(pdf_bytes) if pdf_bytes else None
    orig_pages = count_pages(data) if filename.lower().endswith(".pdf") else None
    u = usage_counter()
    with u["lock"]:
        u["papers"] += 1
        u["pages"] += pages or 0
        u["per_paper"].append(pages)
    return {"pages": pages, "orig_pages": orig_pages, "latex": latex, "pdf": pdf_bytes, "docx": docx_bytes, "problems": problems,
            "fig_notes": fig_notes, "issues": issues, "bib": bib, "sdgs": sdgs, "sdg_added": [],
            "names": names, "images": images, "paper": paper, "orig_text": text, "cite_note": cite_note,
            "gaps": reference_gaps(latex, bib), "wording": wording, "keep_wording": keep_wording,
            "orig_bytes": data if len(data) <= 8_000_000 else b"", "orig_name": filename}


def title_from_latex(latex):
    """The paper's own title (from \\title{...}) for file names; empty if not found."""
    i = latex.find("\\title")
    if i < 0:
        return ""
    j = latex.find("{", i)
    if j < 0:
        return ""
    depth, k = 0, j
    while k < len(latex):
        depth += (latex[k] == "{") - (latex[k] == "}")
        if depth == 0:
            break
        k += 1
    t = latex[j + 1:k]
    t = re.sub(r"\\thanks\{[^}]*\}|\\\\|\\[A-Za-z]+\*?|[{}$~]", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def safe_stem(filename, used):
    raw = os.path.splitext(filename)[0]
    stem = re.sub(r"[^A-Za-z0-9]+", "_", raw).strip("_")[:60] or "paper"
    base, n = stem, 2
    while stem in used:
        stem, n = f"{base}_{n}", n + 1
    used.add(stem)
    return stem


def review_files(out):
    """(change report html, corrections text) for one formatted paper, from its current state."""
    latex, issues = out["latex"], out["issues"]
    title = title_from_latex(latex)
    gaps = out.get("gaps", [])
    sections = change_report(out.get("orig_text", ""), latex, out["bib"], issues, out["fig_notes"], out["sdg_added"],
                       out.get("wording"), out.get("keep_wording", False),
                       out.get("pages"), out.get("orig_pages"))
    page = report_html(title, out.get("filename", ""), sections, issues, gaps, out.get("formatted_by", ""),
                       out.get("formatted_at", ""))
    return page, corrections_text(title, issues, gaps), sections


def make_zip(results):
    """One zip with a folder per paper: .tex, .docx, .pdf, .bib and the figure images."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for r in results:
            if r.get("error"):
                continue
            d = r["stem"]
            z.writestr(f"{d}/{d}_ieee.tex", r["latex"].encode("utf-8"))
            if r["docx"]:
                z.writestr(f"{d}/{d}_ieee.docx", r["docx"])
            if r["pdf"]:
                z.writestr(f"{d}/{d}_ieee.pdf", r["pdf"])
            if r["bib"]:
                z.writestr(f"{d}/refs.bib", r["bib"].encode("utf-8"))
            page, corr, _ = review_files(r)
            z.writestr(f"{d}/{d}_change_report.html", page.encode("utf-8"))
            z.writestr(f"{d}/{d}_corrections_needed.txt", corr.encode("utf-8"))
            for name, (b, e) in zip(r["names"], r["images"]):
                z.writestr(f"{d}/{name}", b)
    return buf.getvalue()


def show_page(col, img, caption):
    """st.image across Streamlit versions (the width argument was renamed)."""
    for kw in ({"width": "stretch"}, {"use_container_width": True}, {}):
        try:
            return col.image(img, caption=caption, **kw)
        except Exception:
            continue


def show_paper(out, idx):
    """Downloads, checks and SDG choices for one formatted paper. idx keeps the widget keys apart."""
    latex, pdf_bytes, docx_bytes, problems = out["latex"], out["pdf"], out["docx"], out["problems"]
    fig_notes, issues, bib, stem = out["fig_notes"], out["issues"], out["bib"], out["stem"]
    col1, col2, col3 = st.columns(3)
    col1.download_button("Download LaTeX (.tex)", latex.encode("utf-8"), file_name=f"{stem}_ieee.tex",
                         mime="application/x-tex", key=f"tex{idx}")
    if docx_bytes:
        col2.download_button("Download Word (.docx)", docx_bytes, file_name=f"{stem}_ieee.docx",
                             mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                             key=f"docx{idx}")
    else:
        col2.warning("Word file could not be made for this paper.")
    if pdf_bytes:
        col3.download_button("Download PDF", pdf_bytes, file_name=f"{stem}_ieee.pdf", mime="application/pdf",
                             key=f"pdf{idx}")
    else:
        col3.warning("PDF could not be made. Open the .tex file in Overleaf instead.")
    if bib:
        st.download_button("Download references (.bib)", bib.encode("utf-8"), file_name=f"{stem}_refs.bib",
                           mime="text/plain", key=f"bib{idx}",
                           help="The references as BibTeX entries, for use with IEEEtran.bst.")
    page, corr, sections = review_files(out)
    gaps = out.get("gaps", [])
    with st.expander("Corrections needed from the author (copy into an e-mail)", expanded=True):
        if gaps:
            st.markdown(f"**References that need author input: {len(gaps)}**")
            for n, short, miss in gaps:
                st.markdown(f"- **[{n}]** {short.replace('$', chr(92) + '$')} - missing: {', '.join(miss)}")
        st.caption("Plain-language message for the author. Use the copy button at the top right of the box.")
        st.code(corr, language=None)
        b1, b2 = st.columns(2)
        b1.download_button("Download corrections (.txt)", corr.encode("utf-8"), file_name=f"{stem}_corrections_needed.txt",
                           mime="text/plain", key=f"corr{idx}")
        b2.download_button("Download change report (.html, printable)", page.encode("utf-8"),
                           file_name=f"{stem}_change_report.html", mime="text/html", key=f"rep{idx}")
    with st.expander("Change report: what the tool changed in this paper"):
        for head, lines in sections:
            st.markdown(f"**{head}**")
            for l in lines:
                st.markdown("- " + str(l).replace("$", chr(92) + "$"))
    st.caption("The PDF uses IEEE's own LaTeX class and the Word file uses IEEE's own Word template. "
               "The .tex file needs the figure images (fig1.png, ...) next to it if you open it in Overleaf "
               "(they are inside the zip).")
    if issues:
        with st.expander(f"IEEE check: {len(issues)} item(s) to review", expanded=True):
            st.caption("These are also comments in the Word file and % CHECK lines in the .tex file. The PDF has no comments.")
            for kind, num, text in issues:
                st.warning(text)
    else:
        st.info("IEEE check passed: every figure, table, equation and reference is cited and numbered correctly.")
    if fig_notes:
        with st.expander("Figure quality", expanded=True):
            for n in fig_notes:
                st.text(n)
    if problems:
        with st.expander("Why some files could not be made", expanded=True):
            for p in problems:
                st.text(p)
    if out["sdgs"]:
        with st.expander("Suggested Sustainable Development Goals (SDG)", expanded=True):
            st.caption("These UN Sustainable Development Goals fit your paper. Choose one or two and where they go. "
                       "Only the official SDG number and name are added - for example \"SDG 9 (Industry, Innovation "
                       "and Infrastructure)\" - and nothing else. The Word, PDF and LaTeX files are made again.")
            options = {f"SDG {g['num']}: {g['name']}": g["num"] for g in out["sdgs"]}
            picked = st.multiselect("Choose one or two SDGs", list(options), max_selections=2, key=f"sdg_pick{idx}")
            where = st.multiselect("Add them to (choose where; nothing is added until you choose)",
                                   ["Abstract", "Introduction", "Keywords"], default=[], key=f"sdg_where{idx}")
            goals = [options[x] for x in picked]
            if goals and where:
                st.caption("Will be added: " + ("keywords " + ", ".join(f"SDG {n}" for n in goals) + "; " if "Keywords" in where else "")
                           + ("sentence \"This work relates to " + sdg_text(goals) + ".\"" if set(where) & {"Abstract", "Introduction"} else ""))
            if out["sdg_added"]:
                st.caption("Already added: " + ", ".join(f"SDG {n}" for n in out["sdg_added"]))
            if st.button("Add to my paper", disabled=not (goals and where), key=f"sdg_btn{idx}"):
                with st.spinner("Adding it and making the files again..."):
                    base = out.get("latex_before_sdg", latex)  # always start from the formatted paper: no doubles
                    new_latex = apply_sdgs(base, goals, where)
                    pdf_b, docx_b, probs = build_outputs(new_latex, out["names"], out["images"], issues, out["paper"])
                    out.update({"latex_before_sdg": base, "latex": new_latex, "pdf": pdf_b, "docx": docx_b,
                                "problems": probs, "sdg_added": goals})
                st.rerun()
    with st.expander("Before / after: your original page next to the formatted page"):
        if st.checkbox("Show the preview (the first pages)", key=f"prev{idx}"):
            if "preview" not in out:
                with st.spinner("Preparing the pages..."):
                    try:
                        orig_pdf = original_as_pdf(out.get("orig_bytes", b""), out.get("orig_name", ""))
                        out["preview"] = (render_pages(orig_pdf) if orig_pdf else None,
                                          render_pages(pdf_bytes) if pdf_bytes else None)
                    except Exception:
                        out["preview"] = (None, None)
            before, after = out["preview"]
            if not after:
                st.info("The formatted PDF is not available, so there is nothing to compare.")
            else:
                if not before:
                    st.info("A preview of your original is only available for PDF uploads (Word files cannot be shown here). "
                            "The formatted pages are shown below.")
                n = max(len(after), len(before or []))
                start = st.number_input("Start at page", 1, n, 1, key=f"pstart{idx}") if n > 1 else 1
                for p in range(start - 1, min(start + 1, n)):
                    left, right = st.columns(2)
                    if before and p < len(before):
                        show_page(left, before[p], f"Original, page {p + 1}")
                    if p < len(after):
                        show_page(right, after[p], f"Formatted, page {p + 1}")
    with st.expander("Show the LaTeX code"):
        st.code(latex, language="latex")


if uploaded_files and st.button(f"Format my paper{'s' if len(uploaded_files) > 1 else ''}", type="primary"):
    fast = speed.startswith("Fast")
    cache = st.session_state.setdefault("done", {})  # only this visitor's own papers, never shared
    used, results = set(), []
    stamp = time.strftime("%Y-%m-%d %H:%M UTC", time.gmtime())
    total = len(uploaded_files)
    for n, up in enumerate(uploaded_files, 1):
        data = up.read()
        key = hashlib.sha256(data + speed.encode() + paper.encode() + str(keep_wording).encode()).hexdigest()
        if key in cache:
            results.append(dict(cache[key], stem=safe_stem(title_from_latex(cache[key]["latex"]) or up.name, used),
                                filename=up.name, formatted_by=USER_EMAIL, formatted_at=stamp))
            continue
        with st.status(f"Formatting paper {n} of {total}: {up.name}", expanded=True) as status:
            started = time.time()
            try:
                if n > 1:
                    time.sleep(4)  # a short pause keeps the free Gemini limit happy
                out = process_paper(up.name, data, fast, paper, keep_wording)
                gc.collect()
                cache[key] = out
                results.append(dict(out, stem=safe_stem(title_from_latex(out["latex"]) or up.name, used),
                                    filename=up.name, formatted_by=USER_EMAIL, formatted_at=stamp))
                status.update(label=f"{up.name}: finished in {time.time() - started:.0f} seconds",
                              state="complete", expanded=False)
            except Exception as e:
                results.append({"stem": "failed", "filename": up.name, "error": str(e)[-600:] or type(e).__name__})
                status.update(label=f"{up.name}: could not be formatted", state="error", expanded=False)
    st.session_state["batch"] = results

batch = st.session_state.get("batch")
if batch:
    good = [r for r in batch if not r.get("error")]
    bad = [r for r in batch if r.get("error")]
    if good:
        st.success(f"Done! {len(good)} of {len(batch)} paper(s) formatted. Download them below"
                   + (", one by one or all together in a zip." if len(batch) > 1 else "."))
    if good:
        rows = [{"No.": i, "Paper": title_from_latex(r["latex"])[:90] or r["filename"],
                 "Pages (formatted)": r.get("pages") if r.get("pages") else "n/a",
                 "Pages (your original)": r.get("orig_pages") if r.get("orig_pages") else "n/a (Word file)",
                 **({"Formatted by": r.get("formatted_by") or "not recorded"} if login_configured() else {})}
                for i, r in enumerate(good, 1)]
        st.markdown(f"**Papers formatted in this round: {len(good)}**")
        st.table(rows)
    if len(good) > 1:
        st.download_button("Download ALL as one zip folder", make_zip(good), file_name="ieee_formatted_papers.zip",
                           mime="application/zip", type="primary", key="zip_all",
                           help="One folder per paper with its Word, PDF, LaTeX, references and figure files.")
    for r in bad:
        st.error(f"{r['filename']}: could not be formatted. {r['error']} Please try this one again on its own.")
    for i, r in enumerate(good):
        if len(batch) > 1:
            with st.expander(f"{r['filename']}", expanded=(i == 0)):
                show_paper(r, i)
        else:
            show_paper(r, i)


_u = usage_counter()
with _u["lock"]:
    _p, _pg = _u["papers"], _u["pages"]
st.divider()
st.caption(f"Papers formatted by this tool since it last started: {_p} (total {_pg} formatted pages). "
           f"Only these two numbers are kept; no paper, title or text is stored. The count starts again at zero "
           f"whenever the app restarts.")
