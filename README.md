# IEEE Formatter: current code (30 Nov 2026, pass 3: built from the four template files)

`app.py` in this folder is the latest version. It is derived from the four files the user supplied, not from any
sample paper:
- IEEE-conference-template-062824 (IEEEtran.cls v1.8b, LaTeX template + its PDF + IEEEtran_HOWTO)
- IEEEtranBST2 (IEEEtran.bst v1.12, IEEEabrv.bib, IEEEfull.bib, IEEEexample.bib, IEEEtran_bst_HOWTO)
- conference-template-letter.docx and conference-template-a4.docx (Strict Open XML)

## Files in the GitHub repo (exact names)
app.py, requirements.txt, packages.txt, IEEEtran.cls, IEEEtran.bst, IEEEabrv.bib,
ieee_template_letter.docx, ieee_template_a4.docx

requirements.txt: streamlit, google-genai, python-docx>=1.2, pymupdf, pypandoc_binary, pillow
packages.txt: texlive-latex-base, texlive-latex-recommended, texlive-latex-extra, texlive-fonts-recommended,
texlive-science (algorithmic), texlive-publishers  (bibtex comes with texlive-latex-base)

## How it works
1. Reads .docx (incl. Strict Open XML) or .pdf; sharpens blurry figures.
2. Gemini writes IEEEtran LaTeX by the template's rules and writes the references as BibTeX entries
   (between "% BIBTEX BEGIN" / "% BIBTEX END" after \end{document}).
3. References: formatted by the official IEEEtran.bst + IEEEabrv.bib (BibTeX run on a tiny document that cites in
   the paper's order, \nocite{*} for uncited entries); control entry applies the template rule "all authors unless
   six or more, then et al." (CTLuse_forced_etal yes, CTLmax_names_forced_etal 5, CTLnames_show_etal 1).
   The .bbl is inlined so the .tex compiles without a .bib; refs.bib is offered as a download. Falls back to
   Gemini's own thebibliography if there is no BibTeX block.
4. Code fixes: official preamble (letter/a4; multi-line macros kept whole), template text removed, bulleted
   "where:" lists -> one sentence, all display equations numbered, align split per line, Eq. refs -> \eqref,
   Figure -> Fig., empty unnumbered sections removed, figures [!t] with full-stop caption and label after caption,
   tables in template grid style, \arraystretch 1.3, 8 pt; column / table* / sidewaystable* by width; long cells
   wrap (never scaled); spanning (\multicolumn) cells ignored when sizing columns.
5. Checks (app, Word comments, PDF notes, % CHECK in .tex); \verb text ignored.
6. PDF: pdflatex with the shipped IEEEtran.cls. Word: Pandoc with the IEEE Word template, mapped to its styles.

## Measured template values the Word output matches (letter template)
| Element | Value |
| --- | --- |
| Page | 8.5x11 in; top 54 pt, bottom 72 pt; title/author sections L/R 44.65 pt; body L/R 45.35 pt, 2 columns, 18 pt gap |
| Title (paper title) | Times New Roman 24 pt, centred, auto spacing before/after |
| Authors | every line 9 pt (name regular; dept and organization italic); one paragraph per row, column breaks; up to 4 per row (template), 3 per row if a single word (email) would not fit a quarter column; part-filled last row centred at full-row column width via explicit spacer columns; 10.8 pt column gap; ~39 pt between rows |
| Affiliations -> Abstract | empty Author paragraph, exact 12.6 pt before -> 26.6 pt gap, same as the Word template |
| Abstract / Keywords | 9 pt bold, justified, first line 13.6/13.7 pt, after 10/6 pt; "Abstract—"/"Keywords—" italic |
| Heading 1 / 5 | 10 pt small caps, centred, before 8 after 4 |
| Heading 2 | 10 pt italic, left, before 6 after 3 |
| Body Text | 10 pt, character spacing -0.05 pt, after 6 pt, line 0.95, first line 14.4 pt, justified |
| Equation | before 12 after 12, line 0.90, centre tab 126 pt, right tab 252 pt, number "(n)" |
| Table head | 8 pt small caps, centred, before 12 after 6, "TABLE I." |
| Table cells | col head 8 pt bold centred; copy 8 pt justified (numbers centred); borders 1/4 pt; rows >= 12 pt; header repeats; padding 5.4 pt L/R; vertically centred |
| Figure caption | 8 pt justified, before 4 after 10, "Fig. 1." |
| References | 8 pt, line exactly 9 pt, after 2.5 pt, hanging 17.7 pt, "[1]" |

Word style comparison with the template: 15 of 16 styles identical; equation differs only because the template's
sample is typed italic text while ours are real Word equations.

## Template-in, template-out tests (all pass)
- IEEE LaTeX template .tex through the app: same fonts, sizes, x positions, title, text block, page count and
  sample-table position (p3 x159.3 y52.7, 8 pt) as IEEE's PDF; vertical shift only from the removed subtitle note
  (IEEE's own template without the note puts the abstract at y 267.0, as ours).
- IEEEexample.bib through IEEEtran.bst: output matches IEEEtran_bst_HOWTO reference list (e.g., [15] S. Zhang ...);
  all 70 entries reach Word with no leftover LaTeX.
- Word from IEEE template text vs official Word template: matches; authors tested for 1, 2, 3, 4 (+long email),
  5 and 7.
- LaTeX author-to-abstract gap is IEEEtran's own (26-41 pt depending on author layout); not altered.
Not testable here: the Gemini call (no key), PDF sticky notes (PyMuPDF not installed), Microsoft Word itself.
