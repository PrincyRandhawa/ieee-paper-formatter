import io
import os
import shutil
import subprocess
import tempfile
import streamlit as st
import docx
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
MIME = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}

PROMPT = """You are an IEEE formatting assistant. Convert the paper below into a complete,
compilable LaTeX file using \\documentclass[conference]{IEEEtran} and \\usepackage{graphicx}.
Use only standard packages (graphicx, amsmath, amssymb, cite). Put references in a
thebibliography environment, not a separate .bib file.
Rules: do not change the scientific content or results. Title in Title Case.
Authors with \\IEEEauthorblockN and \\IEEEauthorblockA. Abstract 150-250 words, no citations.
Index Terms: 4-6 keywords, alphabetical. Sections numbered in IEEE style.
Number all equations; define symbols after each.
Tables as TABLE I with caption above, cited in the text before they appear.
References in IEEE numbered style with \\cite.

FIGURES: the figure images are attached in order, saved as: FIGLIST.
For each one write:
\\begin{figure}[!t] \\centering \\includegraphics[width=\\columnwidth]{FILENAME}
\\caption{...} \\label{fig:N} \\end{figure}
Place each figure just after the paragraph that first mentions it.
Use the author's own caption, rewritten in IEEE style (sentence case, ends with a full stop).
If a figure has no caption, look at the image and write a short accurate one.
Replace text mentions like 'Figure 2' with Fig.~\\ref{fig:2}. Delete old caption lines from the body.
Every figure must be cited in the text before it appears. If a figure is never mentioned,
add a short sentence such as 'as shown in Fig.~\\ref{fig:N}' to the paragraph it best fits.

UNCITED REFERENCES: every reference must be cited at least once with \\cite.
If one is never cited, add the \\cite to the sentence where its topic is discussed.
If no sentence fits, keep it and put % CHECK: uncited reference on the line above it.
Never invent or delete references. Renumber in order of first citation.

Where anything is missing, insert a LaTeX comment starting with % MISSING:.
At the very end add a comment block % FORMAT REPORT: listing every citation you added.
Return only the LaTeX code.

PAPER:
"""


def read_docx(data):
    d = docx.Document(io.BytesIO(data))
    text = "\n".join(p.text for p in d.paragraphs)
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


def ask_gemini(contents):
    last_error = None
    for model in MODELS:
        try:
            return client.models.generate_content(model=model, contents=contents)
        except Exception as e:
            last_error = e
            if getattr(e, "code", None) in (400, 401) and "API key" in str(e):
                st.error("Gemini rejected the API key. Check the GEMINI_API_KEY secret in Streamlit settings.")
                st.caption(f"Details: {e}")
                st.stop()
            # 403, 404 or 429: this model is unavailable or busy, so try the next one
    if getattr(last_error, "code", None) == 429:
        st.error("The free Gemini limit is used up for now. Please try again later.")
    else:
        st.error("None of the Gemini models worked. Check which models your key can use in Google AI Studio.")
    st.caption(f"Details: {last_error}")
    st.stop()


def build_outputs(latex, names, images):
    """Make the PDF and Word files from the LaTeX, with the figures in place."""
    pdf_bytes, docx_bytes = None, None
    problems = []
    with tempfile.TemporaryDirectory() as tmp:
        with open(os.path.join(tmp, "main.tex"), "w", encoding="utf-8") as f:
            f.write(latex)
        for name, (b, e) in zip(names, images):
            with open(os.path.join(tmp, name), "wb") as f:
                f.write(b)

        # PDF: run LaTeX twice so figure and reference numbers come out right
        if shutil.which("pdflatex") is None:
            problems.append("PDF: LaTeX is not installed on the server. Check that packages.txt "
                            "is in GitHub with exactly that name, then reboot the app.")
        else:
            try:
                for _ in range(2):
                    run = subprocess.run(["pdflatex", "-interaction=nonstopmode", "main.tex"],
                                         cwd=tmp, capture_output=True, text=True, timeout=180)
                pdf_path = os.path.join(tmp, "main.pdf")
                if os.path.exists(pdf_path):
                    with open(pdf_path, "rb") as f:
                        pdf_bytes = f.read()
                else:
                    errors = [l for l in run.stdout.splitlines() if l.startswith("!")]
                    problems.append("PDF: LaTeX stopped with: " + " | ".join(errors[:5] or [run.stdout[-800:]]))
            except Exception as e:
                problems.append(f"PDF: {e}")

        # Word: convert the LaTeX with Pandoc
        try:
            docx_path = os.path.join(tmp, "ieee_paper.docx")
            pypandoc.convert_file(os.path.join(tmp, "main.tex"), "docx",
                                  outputfile=docx_path,
                                  extra_args=[f"--resource-path={tmp}"])
            with open(docx_path, "rb") as f:
                docx_bytes = f.read()
        except Exception as e:
            problems.append(f"Word: {str(e)[-800:]}")
    return pdf_bytes, docx_bytes, problems


st.title("Free IEEE Paper Formatter")
st.write("Upload an unformatted paper with figures and get it back in IEEE conference format "
         "as LaTeX, Word and PDF.")
uploaded = st.file_uploader("Upload your paper", type=["docx", "pdf"])

if uploaded and st.button("Format my paper"):
    with st.spinner("Formatting your paper. This can take a minute or two..."):
        data = uploaded.read()
        if uploaded.name.lower().endswith(".docx"):
            text, images = read_docx(data)
        else:
            text, images = read_pdf(data)

        images = [(b, e) for b, e in images if e in MIME]  # PNG and JPEG only
        names = [f"fig{i+1}.{e}" for i, (b, e) in enumerate(images)]
        prompt = PROMPT.replace("FIGLIST", ", ".join(names) or "none")

        contents = [prompt + text]
        contents += [types.Part.from_bytes(data=b, mime_type=MIME[e]) for b, e in images]
        result = ask_gemini(contents)
        latex = result.text.replace("```latex", "").replace("```", "").strip()

        pdf_bytes, docx_bytes, problems = build_outputs(latex, names, images)
        # Keep the results so they stay on screen after a download button is clicked
        st.session_state["out"] = (latex, pdf_bytes, docx_bytes, problems)

if "out" in st.session_state:
    latex, pdf_bytes, docx_bytes, problems = st.session_state["out"]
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
    st.caption("The PDF is the true IEEE two-column layout. The Word file has the same content "
               "but Word cannot copy IEEE's exact layout.")
    if problems:
        with st.expander("Why some files could not be made", expanded=True):
            for p in problems:
                st.text(p)
    with st.expander("Show the LaTeX code"):
        st.code(latex, language="latex")
