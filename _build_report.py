import csv
import pandas as pd
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

NAVY = RGBColor(0x1F, 0x3A, 0x5F)
ACCENT = RGBColor(0x2E, 0x75, 0xB6)
GREY = RGBColor(0x59, 0x59, 0x59)

# ---------- real data from the project ----------
df = pd.read_csv("movies.csv")
df["features"] = df["genres"].fillna("") + " " + df["overview"].fillna("")
tfidf = TfidfVectorizer(stop_words="english")
mat = tfidf.fit_transform(df["features"])
sim = cosine_similarity(mat)
N_MOVIES, N_FEATURES = mat.shape


def top5(title):
    i = df.index[df["title"] == title][0]
    s = sorted(((j, sim[i][j]) for j in range(len(df)) if j != i), key=lambda x: -x[1])[:5]
    return [(df.title[j], df.genres[j], round(v * 100, 1)) for j, v in s]


# ---------- helpers ----------
doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Inches(8.27), Inches(11.69)  # A4
for m in ("left_margin", "right_margin"):
    setattr(sec, m, Inches(1))
sec.top_margin = Inches(0.9)
sec.bottom_margin = Inches(0.9)

st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(11)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
st.paragraph_format.space_after = Pt(6)
st.paragraph_format.line_spacing = 1.15

for name, size, color, before, after in (("Heading 1", 18, NAVY, 18, 8), ("Heading 2", 13, ACCENT, 12, 4)):
    h = doc.styles[name]
    h.font.name = "Calibri"
    h.font.size = Pt(size)
    h.font.bold = True
    h.font.color.rgb = color
    h.element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    h.element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    h.paragraph_format.space_before = Pt(before)
    h.paragraph_format.space_after = Pt(after)
    h.paragraph_format.keep_with_next = True


def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def set_borders(table, color="BFBFBF"):
    tblPr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), color)
        b.append(e)
    tblPr.append(b)


def cell_margins(table, top=50, bottom=50, left=90, right=90):
    tblPr = table._tbl.tblPr
    m = OxmlElement("w:tblCellMar")
    for k, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        e = OxmlElement(f"w:{k}")
        e.set(qn("w:w"), str(v))
        e.set(qn("w:type"), "dxa")
        m.append(e)
    tblPr.append(m)


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    e = OxmlElement("w:tblHeader")
    trPr.append(e)


def no_split(row):
    trPr = row._tr.get_or_add_trPr()
    e = OxmlElement("w:cantSplit")
    trPr.append(e)


def para(text="", bold=False, italic=False, size=None, color=None, align=None, after=None, before=None, style=None):
    p = doc.add_paragraph(style=style)
    if text:
        r = p.add_run(text)
        r.bold, r.italic = bold, italic
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = color
    if align is not None:
        p.alignment = align
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    if before is not None:
        p.paragraph_format.space_before = Pt(before)
    return p


def rich(parts, style=None):
    """parts: list of (text, bold)"""
    p = doc.add_paragraph(style=style)
    for t, b in parts:
        p.add_run(t).bold = b
    return p


def bullet(text, lead=None):
    p = doc.add_paragraph(style="List Bullet")
    if lead:
        p.add_run(lead).bold = True
    p.add_run(text)
    p.paragraph_format.space_after = Pt(3)
    return p


def code_block(lines):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_borders(t, "D9D9D9")
    cell_margins(t, 80, 80, 140, 140)
    c = t.rows[0].cells[0]
    shade(c, "F4F6F8")
    c.paragraphs[0].text = ""
    for i, ln in enumerate(lines):
        p = c.paragraphs[0] if i == 0 else c.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(ln if ln else " ")
        r.font.name = "Consolas"
        r.element.rPr.rFonts.set(qn("w:eastAsia"), "Consolas")
        r.font.size = Pt(9)
    sp = doc.add_paragraph(); sp.paragraph_format.space_after = Pt(0); sp.paragraph_format.line_spacing = Pt(6)


def table(headers, rows, widths, align_center=(), font=10):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    set_borders(t)
    cell_margins(t)
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        shade(c, "1F3A5F")
        c.width = Inches(widths[i])
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(font)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if i in align_center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    repeat_header(t.rows[0])
    for n, row in enumerate(rows):
        cells = t.add_row().cells
        no_split(t.rows[-1])
        for i, v in enumerate(row):
            cells[i].width = Inches(widths[i])
            if n % 2 == 1:
                shade(cells[i], "F2F6FA")
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(v))
            r.font.size = Pt(font)
            if i in align_center:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sp = doc.add_paragraph(); sp.paragraph_format.space_after = Pt(0); sp.paragraph_format.line_spacing = Pt(6)
    return t


def caption(text):
    p = para(text, italic=True, size=9.5, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)
    return p


def figure(path, cap, width=6.2):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(path, width=Inches(width))
    # thin border around picture paragraph
    pPr = p._p.get_or_add_pPr()
    bd = OxmlElement("w:pBdr")
    for edge in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "2")
        e.set(qn("w:color"), "BFBFBF")
        bd.append(e)
    pPr.append(bd)
    caption(cap)


def add_field(run, instr):
    for t, txt in (("begin", None), (None, instr), ("end", None)):
        if t:
            f = OxmlElement("w:fldChar")
            f.set(qn("w:fldCharType"), t)
            run._r.append(f)
        else:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = txt
            run._r.append(it)


def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


# ---------- cover page ----------
para("", after=20)
para("PROJECT REPORT", bold=True, size=12, color=ACCENT, align=WD_ALIGN_PARAGRAPH.LEFT, after=4)
para("Movie Recommendation System", bold=True, size=30, color=NAVY, after=2)
para("Content-Based Filtering using TF-IDF and Cosine Similarity", size=14, color=GREY, after=14)

# accent rule
p = para("", after=14)
pPr = p._p.get_or_add_pPr()
bd = OxmlElement("w:pBdr")
e = OxmlElement("w:bottom")
e.set(qn("w:val"), "single")
e.set(qn("w:sz"), "18")
e.set(qn("w:space"), "1")
e.set(qn("w:color"), "2E75B6")
bd.append(e)
pPr.append(bd)

meta = [
    ("Author", "Jay"),
    ("Project", "Jay Movie Recommender"),
    ("Date", "December 2026"),
    ("Language", "Python 3.14"),
    ("Framework", "Streamlit 1.68.0"),
    ("ML Library", "scikit-learn 1.10.0"),
]
t = doc.add_table(rows=0, cols=2)
t.autofit = False
cell_margins(t, 40, 40, 0, 90)
for k, v in meta:
    c = t.add_row().cells
    c[0].width, c[1].width = Inches(1.5), Inches(4.5)
    r = c[0].paragraphs[0].add_run(k)
    r.bold = True
    r.font.color.rgb = NAVY
    c[1].paragraphs[0].add_run(v)
    for x in c:
        x.paragraphs[0].paragraph_format.space_after = Pt(0)

# first-page screenshot on cover
para("", after=8)
figure("screenshot_2_inception.png", "Figure: The Movie Recommendation System web interface", width=4.6)
page_break()

# ---------- contents ----------
doc.add_heading("Contents", level=1)
toc = [
    "1.  Introduction",
    "2.  Technology Stack",
    "3.  Project Structure",
    "4.  Dataset",
    "5.  Methodology",
    "6.  Implementation",
    "7.  Results and Screenshots",
    "8.  Installation and Usage",
    "9.  Limitations and Future Work",
    "10. Conclusion",
]
for x in toc:
    para(x, after=3, size=11.5)
page_break()

# ---------- 1 Introduction ----------
doc.add_heading("1. Introduction", 1)
para(
    "Jay Movie Recommender is a content-based movie recommendation system built with Python and Streamlit. "
    "The user selects any movie from a dropdown, and the application instantly displays the five most similar movies, "
    "together with their genres, plot overview and a similarity percentage."
)
doc.add_heading("1.1 Objective", 2)
para(
    "The objective of this project is to demonstrate how classical Natural Language Processing techniques can be used "
    "to recommend items without needing any user rating history. Movies are compared purely by their content: genres and plot description."
)
doc.add_heading("1.2 Key Features", 2)
bullet(" Select any of the 20 movies from a dropdown list.", "Interactive selection:")
bullet(" Top 5 most similar movies are shown instantly.", "Instant recommendations:")
bullet(" Each recommendation shows its genres, overview and a similarity score in percent.", "Transparent results:")
bullet(" The data and the similarity matrix are cached, so the app stays fast on every interaction.", "Efficient:")
bullet(" Covers both Hollywood and Bollywood titles (10 each).", "Diverse dataset:")

# ---------- 2 Tech stack ----------
doc.add_heading("2. Technology Stack", 1)
para("The project uses three Python packages. Exact versions are pinned in requirements.txt for reproducibility.")
table(
    ["Package", "Version", "Purpose"],
    [
        ("streamlit", "1.68.0", "Web user interface and caching"),
        ("pandas", "3.1.2", "Loading movies.csv and DataFrame handling"),
        ("scikit-learn", "1.10.0", "TfidfVectorizer and cosine_similarity"),
    ],
    [1.6, 1.1, 3.3],
)

# ---------- 3 Structure ----------
doc.add_heading("3. Project Structure", 1)
code_block([
    "Jay_Movie-Recommender/",
    "|-- app.py                Main Streamlit web application",
    "|-- movies.csv            Dataset of 20 Hollywood and Bollywood movies",
    "|-- requirements.txt      Python dependencies (pinned versions)",
    "|-- take_screenshots.py   Playwright script used to capture the UI screenshots",
    "`-- screenshot_*.png      Screenshots of the running application",
])

# ---------- 4 Dataset ----------
doc.add_heading("4. Dataset", 1)
para(
    f"The dataset movies.csv contains {N_MOVIES} movies (10 Hollywood and 10 Bollywood) with four columns: "
    "movie_id, title, genres and overview. The overview is a short plot summary."
).paragraph_format.keep_with_next = True
rows = [(r.movie_id, r.title, r.genres.replace(",", ", ")) for r in df.itertuples()]
table(["ID", "Title", "Genres"], rows, [0.5, 2.7, 2.8], align_center=(0,), font=9.5)
caption("Table: Movies in the dataset")

# ---------- 5 Methodology ----------
doc.add_heading("5. Methodology", 1)
para("The recommendation engine follows four steps, each of which is implemented in app.py.")
doc.add_heading("Step 1: Feature Engineering", 2)
para("The genres and overview columns of each movie are merged into one text string called features. This gives the model richer text to compare.")
doc.add_heading("Step 2: TF-IDF Vectorization", 2)
para(
    "Term Frequency-Inverse Document Frequency (TF-IDF) converts each features string into a numeric vector. "
    "A word receives a high weight if it occurs often in one movie description but rarely across all movies, which makes distinctive words more important. "
    "Common English stop words such as 'the' and 'is' are removed. "
    f"For this dataset the result is a matrix with {N_MOVIES} rows (movies) and {N_FEATURES} columns (unique terms)."
)
doc.add_heading("Step 3: Cosine Similarity", 2)
para("The similarity between two movies A and B is the cosine of the angle between their TF-IDF vectors:")
p = para("similarity(A, B) = (A . B) / (||A|| x ||B||)", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, color=NAVY, before=4, after=6)
para(
    f"This produces a {N_MOVIES} x {N_MOVIES} matrix. A score of 1.0 means identical content and 0.0 means no shared terms."
)
doc.add_heading("Step 4: Top-5 Retrieval", 2)
para(
    "For the selected movie, its row in the matrix is sorted in descending order. The movie itself is excluded, "
    "the top five results are kept, and the scores are multiplied by 100 to display them as percentages."
)

# ---------- 6 Implementation ----------
doc.add_heading("6. Implementation", 1)
para("The main functions of app.py are shown below.")
doc.add_heading("6.1 Data loading and feature creation", 2)
code_block([
    "@st.cache_data",
    "def load_data():",
    '    df = pd.read_csv("movies.csv")',
    '    df["features"] = df["genres"].fillna("") + " " + df["overview"].fillna("")',
    "    return df",
])
doc.add_heading("6.2 Similarity matrix", 2)
code_block([
    "@st.cache_data",
    "def build_similarity(df):",
    '    tfidf = TfidfVectorizer(stop_words="english")',
    '    tfidf_matrix = tfidf.fit_transform(df["features"])',
    "    return cosine_similarity(tfidf_matrix, tfidf_matrix)",
])
doc.add_heading("6.3 Recommendation function", 2)
code_block([
    "def get_recommendations(title, df, sim_matrix, top_n=5):",
    '    idx = df.index[df["title"] == title].tolist()[0]',
    "    scores = sorted(enumerate(sim_matrix[idx]), key=lambda x: x[1], reverse=True)",
    "    scores = [s for s in scores if s[0] != idx][:top_n]   # exclude the movie itself",
    "    ...",
])
rich([("Performance: ", True), ("Both load_data() and build_similarity() use @st.cache_data, so the CSV is read and the matrix is computed only once, even when the user changes the dropdown repeatedly.", False)])

# ---------- 7 Results ----------
doc.add_heading("7. Results and Screenshots", 1)
para("The screenshots below were captured from the running application. The left panel shows the selected movie; the right panel lists the recommendations with their similarity scores.").paragraph_format.keep_with_next = True

doc.add_heading("7.1 Example 1: The Dark Knight", 2)
figure("screenshot_1_dark_knight.png", "Figure 1: Recommendations for 'The Dark Knight'")
table(["#", "Recommended movie", "Genres", "Similarity"],
      [(i + 1, a, b.replace(",", ", "), f"{c}%") for i, (a, b, c) in enumerate(top5("The Dark Knight"))],
      [0.4, 2.2, 2.4, 1.0], align_center=(0, 3))
para(
    "The Godfather ranks first because it shares the Crime and Drama genres and a crime-and-power theme with The Dark Knight.",
    after=10,
)

doc.add_heading("7.2 Example 2: Inception", 2)
figure("screenshot_2_inception.png", "Figure 2: Recommendations for 'Inception'")
table(["#", "Recommended movie", "Genres", "Similarity"],
      [(i + 1, a, b.replace(",", ", "), f"{c}%") for i, (a, b, c) in enumerate(top5("Inception"))],
      [0.4, 2.2, 2.4, 1.0], align_center=(0, 3))
para(
    "The Avengers and Interstellar are recommended first because they share the Sci-Fi genre and the Adventure genre with Inception.",
    after=10,
)

doc.add_heading("7.3 Example 3: Dangal (Bollywood)", 2)
figure("screenshot_3_dangal.png", "Figure 3: Recommendations for 'Dangal'")
table(["#", "Recommended movie", "Genres", "Similarity"],
      [(i + 1, a, b.replace(",", ", "), f"{c}%") for i, (a, b, c) in enumerate(top5("Dangal"))],
      [0.4, 2.2, 2.4, 1.0], align_center=(0, 3))
para(
    "Sholay and Lagaan are the closest matches. Both are Indian films set in rural villages, and Lagaan also shares the Sport and Drama genres with Dangal.",
    after=10,
)

doc.add_heading("7.4 Observations", 2)
bullet(" Recommendations are meaningful: related genres and themes rank highest.", "Quality:")
bullet(
    " Scores are modest (about 1% to 13%) because each movie description is short and the dataset is small, so few words overlap. "
    "The ranking is more important than the absolute percentage.",
    "Scores:",
)
bullet(" Results appear immediately thanks to caching.", "Speed:")

# ---------- 8 Installation ----------
doc.add_heading("8. Installation and Usage", 1)
doc.add_heading("Step 1: Open a terminal in the project folder", 2)
code_block(['cd "C:\\Users\\jaypa\\OneDrive\\Desktop\\Jay_Movie-Recommender"'])
doc.add_heading("Step 2: Install dependencies", 2)
code_block(["python -m pip install -r requirements.txt"])
doc.add_heading("Step 3: Run the application", 2)
code_block(["python -m streamlit run app.py"])
para("The app opens automatically at http://localhost:8501 in the web browser.")
doc.add_heading("Step 4: Use and stop the app", 2)
para("Choose a movie in the left panel. The right panel updates immediately with the top five similar movies. Press Ctrl + C in the terminal to stop the server.")
rich([("Note: ", True), ("Always run the app from inside the project folder so that movies.csv is found.", False)])

# ---------- 9 Limitations ----------
doc.add_heading("9. Limitations and Future Work", 1)
doc.add_heading("Limitations", 2)
bullet(" Only 20 movies are included, which limits recommendation variety.")
bullet(" Only genres and plot text are used; cast, director, ratings and year are ignored.")
bullet(" TF-IDF matches words, not meaning, so synonyms are not recognised.")
doc.add_heading("Future work", 2)
bullet(" Use a larger dataset such as TMDB or MovieLens.")
bullet(" Add movie posters, ratings and release year to the interface.")
bullet(" Use word embeddings or transformer models for semantic similarity.")
bullet(" Combine with collaborative filtering for a hybrid recommender.")
bullet(" Deploy the app online with Streamlit Community Cloud.")

# ---------- 10 Conclusion ----------
doc.add_heading("10. Conclusion", 1)
para(
    "The project successfully implements a working content-based movie recommender. "
    "By combining TF-IDF vectorization with cosine similarity, the system finds movies with similar genres and themes "
    "and presents them in a clear, interactive Streamlit interface. The approach is simple, fast and easy to extend with more data and richer features."
)

# ---------- header / footer ----------
sec.different_first_page_header_footer = True
hp = sec.header.paragraphs[0]
hp.text = "Movie Recommendation System  |  Project Report"
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
for r in hp.runs:
    r.font.size = Pt(9)
    r.font.color.rgb = GREY
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run("Page ")
r.font.size = Pt(9)
r.font.color.rgb = GREY
r2 = fp.add_run()
r2.font.size = Pt(9)
r2.font.color.rgb = GREY
add_field(r2, "PAGE")

TBLPR = ["tblStyle","tblpPr","tblOverlap","bidiVisual","tblStyleRowBandSize","tblStyleColBandSize","tblW","jc","tblCellSpacing","tblInd","tblBorders","shd","tblLayout","tblCellMar","tblLook"]
PPR = ["pStyle","keepNext","keepLines","pageBreakBefore","framePr","widowControl","numPr","suppressLineNumbers","pBdr","shd","tabs","suppressAutoHyphens","kinsoku","wordWrap","overflowPunct","topLinePunct","autoSpaceDE","autoSpaceDN","bidi","adjustRightInd","snapToGrid","spacing","ind","contextualSpacing","mirrorIndents","suppressOverlap","jc","textDirection","textAlignment","textboxTightWrap","outlineLvl","divId","cnfStyle","rPr","sectPr","pPrChange"]


def reorder(parent, order):
    def key(el):
        n = el.tag.split("}")[1]
        return order.index(n) if n in order else len(order)
    kids = sorted(list(parent), key=key)
    for k in kids:
        parent.remove(k)
    for k in kids:
        parent.append(k)


for el in doc.element.body.iter(qn("w:tblPr")):
    reorder(el, TBLPR)
for el in doc.element.body.iter(qn("w:pPr")):
    reorder(el, PPR)

doc.core_properties.title = "Movie Recommendation System - Project Report"
doc.core_properties.author = "Jay"
doc.save("Movie_Recommender_Report.docx")
print("saved")



