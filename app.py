import io
import zipfile
import streamlit as st
import docx
import fitz  # PyMuPDF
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


st.title("Free IEEE Paper Formatter")
st.write("Upload an unformatted paper with figures and get it back in IEEE conference format.")
uploaded = st.file_uploader("Upload your paper", type=["docx", "pdf"])

if uploaded and st.button("Format my paper"):
    with st.spinner("Formatting your paper. This can take a minute..."):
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
        result, last_error = None, None
        for model in MODELS:
            try:
                result = client.models.generate_content(model=model, contents=contents)
                break
            except Exception as e:
                last_error = e
                code = getattr(e, "code", None)
                if code in (400, 401) and "API key" in str(e):
                    st.error("Gemini rejected the API key. Check the GEMINI_API_KEY secret in Streamlit settings.")
                    st.caption(f"Details: {e}")
                    st.stop()
                # 403, 404 or 429: this model is unavailable or busy, so try the next one

        if result is None:
            code = getattr(last_error, "code", None)
            if code == 429:
                st.error("The free Gemini limit is used up for now. Please try again later.")
            else:
                st.error("None of the Gemini models worked. Check which models your key can use in Google AI Studio.")
            st.caption(f"Details: {last_error}")
            st.stop()
        latex = result.text.replace("```latex", "").replace("```", "").strip()

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            z.writestr("main.tex", latex)
            for name, (b, e) in zip(names, images):
                z.writestr(name, b)

    st.success("Done! Download the zip and upload it to Overleaf (New Project > Upload Project).")
    st.download_button("Download .zip for Overleaf", buf.getvalue(),
                       file_name="ieee_paper.zip", mime="application/zip")
    st.code(latex, language="latex")
