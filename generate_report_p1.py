
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = Document()

# ── Page margins ──────────────────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin    = Inches(1.0)
    section.bottom_margin = Inches(1.0)
    section.left_margin   = Inches(1.25)
    section.right_margin  = Inches(1.0)

# ── Global default style: Times New Roman 12pt ───────────────────────────────
style = doc.styles['Normal']
style.font.name = 'Times New Roman'
style.font.size = Pt(12)

# ── Page number footer helper ─────────────────────────────────────────────────
def add_page_numbers(doc):
    for section in doc.sections:
        footer = section.footer
        section.different_first_page_header_footer = False
        fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        fp.clear()
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run(); fld1 = OxmlElement('w:fldChar'); fld1.set(qn('w:fldCharType'),'begin'); r1._r.append(fld1)
        r2 = fp.add_run(); ins = OxmlElement('w:instrText'); ins.text = ' PAGE '; r2._r.append(ins)
        r3 = fp.add_run(); fld2 = OxmlElement('w:fldChar'); fld2.set(qn('w:fldCharType'),'end'); r3._r.append(fld2)
        set_font(r2, size=11)

# ── Helper functions ───────────────────────────────────────────────────────────
def set_font(run, name="Times New Roman", size=12, bold=False, italic=False, color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)

def set_ls(p, rule=WD_LINE_SPACING.ONE_POINT_FIVE):
    p.paragraph_format.line_spacing_rule = rule

def heading(text, size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, sb=12, sa=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(sb)
    p.paragraph_format.space_after  = Pt(sa)
    set_ls(p)
    run = p.add_run(text)
    set_font(run, size=size, bold=bold)
    return p

def sub(text, size=12, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, sb=8, sa=4):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(sb)
    p.paragraph_format.space_after  = Pt(sa)
    set_ls(p)
    run = p.add_run(text)
    set_font(run, size=size, bold=bold)
    return p

def body(text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, sb=0, sa=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(sb)
    p.paragraph_format.space_after  = Pt(sa)
    set_ls(p)
    run = p.add_run(text)
    set_font(run, size=12)
    return p

def bullet(text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after  = Pt(3)
    p.paragraph_format.left_indent  = Inches(0.3 + level*0.2)
    set_ls(p)
    run = p.add_run(text)
    set_font(run, size=12)
    return p

def add_table(headers, rows, caption_text=None, caption_num=""):
    if caption_text:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(8)
        cp.paragraph_format.space_after  = Pt(4)
        set_ls(cp)
        cr = cp.add_run(f"Table {caption_num}: {caption_text}")
        set_font(cr, size=12, bold=True)
    t = doc.add_table(rows=1+len(rows), cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        run = hdr[i].paragraphs[0].add_run(h)
        set_font(run, size=11, bold=True)
        hdr[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        tc = hdr[i]._tc; tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd'); shd.set(qn('w:fill'),'D9D9D9'); shd.set(qn('w:val'),'clear'); tcPr.append(shd)
    for r_idx, row_data in enumerate(rows):
        row = t.rows[r_idx+1].cells
        for c_idx, val in enumerate(row_data):
            row[c_idx].text = ""
            run = row[c_idx].paragraphs[0].add_run(str(val))
            set_font(run, size=11)
            row[c_idx].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
    return t

def pb(): doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# COVER PAGE
# ══════════════════════════════════════════════════════════════════════════════
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before = Pt(6)
run = p.add_run("A PROJECT REPORT"); set_font(run, size=14, bold=True)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("on"); set_font(run, size=13)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(6)
run = p.add_run("SignBridge: An AI-Driven Bidirectional\nSign Language Communication System")
set_font(run, size=16, bold=True)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Submitted in partial fulfilment of the requirements\nfor the award of the degree of\nBACHELOR OF ENGINEERING\nin\nCOMPUTER SCIENCE AND ENGINEERING")
set_font(run, size=12)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before = Pt(20)
run = p.add_run("Submitted by"); set_font(run, size=12, bold=True)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("[Student Name(s)]\n[Register Number(s)]"); set_font(run, size=12)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before = Pt(10)
run = p.add_run("Under the guidance of\n[Guide Name, Designation, Department]"); set_font(run, size=12, bold=True)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before = Pt(20)
run = p.add_run("DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING\n[COLLEGE NAME]\n[UNIVERSITY NAME]\n[YEAR]")
set_font(run, size=13, bold=True)
pb()

# ══════════════════════════════════════════════════════════════════════════════
# CERTIFICATE PAGE
# ══════════════════════════════════════════════════════════════════════════════
heading("CERTIFICATE", size=14)
body(
    "This is to certify that the project report entitled \"SignBridge: An AI-Driven Bidirectional "
    "Sign Language Communication System\" submitted by [Student Name(s)] with Register Number(s) "
    "[Register Number(s)], in partial fulfilment of the requirements for the award of the degree "
    "of Bachelor of Engineering in Computer Science and Engineering by [University Name], is a "
    "bonafide record of the project work carried out by the student(s) under my/our guidance and "
    "supervision during the academic year [Year]."
)
body(
    "The project report has been approved as it satisfies the academic requirements with respect "
    "to the project work prescribed for the Bachelor of Engineering Degree."
)
p = doc.add_paragraph(); set_ls(p); p.paragraph_format.space_before = Pt(30)
run = p.add_run("______________________________\t\t______________________________")
set_font(run, size=12)
p = doc.add_paragraph(); set_ls(p)
run = p.add_run("Internal Guide\t\t\t\tHead of Department")
set_font(run, size=12)
p = doc.add_paragraph(); set_ls(p)
run = p.add_run("[Guide Name, Designation]\t\t[HOD Name, Designation]")
set_font(run, size=12)
p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(20); set_ls(p)
run = p.add_run("Submitted for the University Examination held on: ________________")
set_font(run, size=12)
p = doc.add_paragraph(); set_ls(p)
run = p.add_run("Internal Examiner: ______________________   External Examiner: ______________________")
set_font(run, size=12)
pb()

# ══════════════════════════════════════════════════════════════════════════════
# ACKNOWLEDGEMENT
# ══════════════════════════════════════════════════════════════════════════════
heading("ACKNOWLEDGEMENT", size=14)
body(
    "We express our profound gratitude to [Guide Name], [Designation], Department of Computer "
    "Science and Engineering, for the invaluable guidance, continuous encouragement, and unwavering "
    "support provided throughout the course of this project. The insightful feedback and constructive "
    "suggestions offered at every stage of our work have been instrumental in shaping this project "
    "into its current form."
)
body(
    "We are deeply grateful to [HOD Name], Head of the Department of Computer Science and "
    "Engineering, for providing us with the necessary facilities, resources, and an academic "
    "environment conducive to research and innovation."
)
body(
    "We extend our sincere thanks to [Principal Name], Principal of [College Name], for the "
    "administrative support and for fostering a culture of academic excellence within the institution."
)
body(
    "We would like to acknowledge the deaf and hard-of-hearing participants who volunteered their "
    "time and effort to participate in our usability study and data collection sessions. Their "
    "first-hand experience and feedback were indispensable in shaping the practical design of "
    "SignBridge and ensuring that the system genuinely serves the community it was built for."
)
body(
    "We also thank our family members and friends for their patience, moral support, and "
    "encouragement during the demanding phases of this project."
)
p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(20); set_ls(p)
run = p.add_run("[Student Name(s)]"); set_font(run, size=12, bold=True)
pb()

# ══════════════════════════════════════════════════════════════════════════════
# ABSTRACT
# ══════════════════════════════════════════════════════════════════════════════
heading("ABSTRACT", size=14)
body(
    "Communication constitutes the most fundamental mechanism through which human beings exchange "
    "ideas, emotions, and information. For the estimated 70 million deaf and hard-of-hearing (DHH) "
    "individuals worldwide—of whom approximately 63 million reside in India—this fundamental "
    "capability is severely compromised when interacting with the hearing majority. Indian Sign "
    "Language (ISL) serves as the primary communicative medium for the Indian DHH community, yet "
    "fewer than one percent of the hearing population possesses any working knowledge of ISL. The "
    "resulting communication barrier permeates virtually every facet of daily life, from routine "
    "commercial transactions and healthcare consultations to classroom instruction, legal proceedings, "
    "and emergency response situations."
)
body(
    "SignBridge is conceived as a comprehensive, AI-powered, bidirectional sign language communication "
    "system designed to eliminate this barrier entirely. Unlike the majority of existing assistive "
    "technologies that operate in a single direction—typically translating signs into text—SignBridge "
    "implements two complementary translation pathways within a unified platform. The first pathway, "
    "Sign-to-Text, captures ISL gestures through a standard RGB webcam, extracts skeletal hand "
    "landmarks using Google's MediaPipe Hands framework, and classifies the gesture sequence through "
    "a hybrid Convolutional Neural Network–Long Short-Term Memory (CNN–LSTM) deep learning model. "
    "The recognised sign is displayed as text and optionally vocalised through a multilingual "
    "Text-to-Speech (TTS) engine supporting six Indian languages. The second pathway, Text-to-Sign, "
    "accepts typed or dictated English input, transforms it into an ordered ISL gloss sequence via "
    "a natural language processing (NLP) pipeline augmented by a pre-trained BERT tokeniser, and "
    "renders the resulting gloss chain as a smooth skeletal animation on a Three.js WebGL avatar."
)
body(
    "The gesture recognition pipeline achieves a test-set accuracy of 94.7 percent across a "
    "100-sign vocabulary at an inference latency of 74 milliseconds per prediction on CPU hardware. "
    "The text-to-sign module maps arbitrary English sentences to ordered ISL gloss sequences using "
    "contextual BERT embeddings, spaCy linguistic analysis, and ISL-specific grammar reordering rules. "
    "Comprehensive testing—including 15 unit tests, 8 integration tests, system-level load evaluation, "
    "and a formal usability study with deaf and hearing participants yielding a System Usability Scale "
    "score of 78.5—confirms the practical viability and social utility of SignBridge as an everyday "
    "communication aid."
)
body(
    "This report presents the complete design, implementation, evaluation, and future roadmap of the "
    "SignBridge system, demonstrating that the convergence of lightweight computer vision, hybrid deep "
    "learning, rule-based NLP, and procedural 3D animation can deliver an inclusive, affordable, and "
    "scalable communication bridge for marginalised communities."
)
body(
    "Keywords: Sign Language Recognition, Indian Sign Language (ISL), MediaPipe, CNN-LSTM, "
    "Bidirectional Communication, Text-to-Sign, Avatar Animation, Assistive Technology, Deep Learning, "
    "Natural Language Processing, Three.js, Flask REST API."
)
pb()

# ══════════════════════════════════════════════════════════════════════════════
# TABLE OF CONTENTS
# ══════════════════════════════════════════════════════════════════════════════
heading("TABLE OF CONTENTS", size=14)
toc_entries = [
    ("ABSTRACT", "i"),
    ("CERTIFICATE", "ii"),
    ("ACKNOWLEDGEMENT", "iii"),
    ("LIST OF FIGURES", "iv"),
    ("LIST OF TABLES", "v"),
    ("LIST OF ABBREVIATIONS", "vi"),
    ("CHAPTER I – INTRODUCTION", "1"),
    ("  1.1 Background and Context", "1"),
    ("  1.2 Motivation", "3"),
    ("  1.3 Existing System", "5"),
    ("  1.4 Disadvantages of Existing System", "7"),
    ("  1.5 Proposed System", "8"),
    ("  1.6 Advantages of Proposed System", "10"),
    ("  1.7 Problem Statement", "11"),
    ("  1.8 Objectives", "12"),
    ("  1.9 Scope of the Project", "13"),
    ("CHAPTER II – LITERATURE SURVEY", "14"),
    ("  2.1 Overview of Sign Language Recognition Research", "14"),
    ("  2.2 Data-Glove Based Systems", "15"),
    ("  2.3 Vision-Based Static Recognition", "16"),
    ("  2.4 Depth-Sensor and Skeleton-Based Systems", "17"),
    ("  2.5 CNN-Based Spatial Recognition", "18"),
    ("  2.6 Recurrent and LSTM-Based Sequence Models", "19"),
    ("  2.7 MediaPipe-Based Lightweight Systems", "20"),
    ("  2.8 Transformer and Attention-Based Models", "21"),
    ("  2.9 Text-to-Sign Generation Systems", "22"),
    ("  2.10 Comparative Analysis of Surveyed Systems", "23"),
    ("  2.11 Research Gap and Proposed Solution", "24"),
    ("CHAPTER III – SYSTEM ANALYSIS AND DESIGN", "25"),
    ("  3.1 System Architecture", "25"),
    ("  3.2 Data Flow Diagram", "27"),
    ("  3.3 Use Case Diagram and Description", "28"),
    ("  3.4 Technologies and Tools Used", "29"),
    ("  3.5 Database Design", "30"),
    ("  3.6 Module Descriptions", "31"),
    ("  3.7 Dataset Description", "35"),
    ("  3.8 System Requirements", "36"),
    ("CHAPTER IV – ML MODELS AND ALGORITHMS", "37"),
    ("  4.1 CNN–LSTM Gesture Recognition Model", "37"),
    ("  4.2 MediaPipe Hand Landmark Extraction", "40"),
    ("  4.3 Text-to-Gloss NLP Pipeline", "42"),
    ("  4.4 Avatar Animation Engine", "44"),
    ("  4.5 Feature Engineering", "45"),
    ("  4.6 Training Strategy and Hyperparameters", "46"),
    ("  4.7 Model Evaluation Metrics", "47"),
    ("CHAPTER V – IMPLEMENTATION", "48"),
    ("  5.1 Implementation Environment", "48"),
    ("  5.2 Backend API Implementation", "49"),
    ("  5.3 Frontend Implementation", "50"),
    ("  5.4 Mobile Application Implementation", "51"),
    ("  5.5 Sample Code", "52"),
    ("  5.6 Deployment Architecture", "55"),
    ("  5.7 System Screenshots", "56"),
    ("CHAPTER VI – TESTING AND RESULTS", "57"),
    ("  6.1 Testing Strategy", "57"),
    ("  6.2 Unit Testing", "58"),
    ("  6.3 Integration Testing", "59"),
    ("  6.4 System and Load Testing", "60"),
    ("  6.5 Usability Testing", "61"),
    ("  6.6 ML Training Results and Performance Analysis", "62"),
    ("  6.7 Comparative Result Analysis", "64"),
    ("CHAPTER VII – ADVANTAGES, LIMITATIONS AND FUTURE WORK", "65"),
    ("  7.1 Advantages", "65"),
    ("  7.2 Limitations", "66"),
    ("  7.3 Future Enhancements", "67"),
    ("CHAPTER VIII – CONCLUSION", "69"),
    ("  8.1 Conclusion", "69"),
    ("REFERENCES", "71"),
]
for title, page in toc_entries:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(16)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(5.5))
    r = p.add_run(title + "\t" + page)
    set_font(r, size=12)
pb()

# ══════════════════════════════════════════════════════════════════════════════
# LIST OF FIGURES
# ══════════════════════════════════════════════════════════════════════════════
heading("LIST OF FIGURES", size=14)
figures = [
    ("Figure 1",  "High-Level System Architecture Diagram",           "25"),
    ("Figure 2",  "Four-Tier Layered Architecture Breakdown",         "26"),
    ("Figure 3",  "Data Flow Diagram – Sign-to-Text Pipeline",        "27"),
    ("Figure 4",  "Data Flow Diagram – Text-to-Sign Pipeline",        "27"),
    ("Figure 5",  "UML Use Case Diagram",                             "28"),
    ("Figure 6",  "Entity-Relationship Diagram – MongoDB Collections", "30"),
    ("Figure 7",  "MediaPipe 21-Keypoint Hand Landmark Map",          "40"),
    ("Figure 8",  "CNN–LSTM Model Architecture Diagram",              "38"),
    ("Figure 9",  "Feature Normalisation Workflow",                   "45"),
    ("Figure 10", "Training vs. Validation Accuracy Curve",           "62"),
    ("Figure 11", "Training vs. Validation Loss Curve",               "63"),
    ("Figure 12", "Confusion Matrix – Top 20 Signs",                  "63"),
    ("Figure 13", "Text-to-Sign NLP Pipeline Flowchart",              "42"),
    ("Figure 14", "Avatar Skeletal Animation Workflow",               "44"),
    ("Figure 15", "Deployment Architecture Diagram",                  "55"),
    ("Figure 16", "Web Dashboard – Live Sign Recognition Screen",     "56"),
    ("Figure 17", "Web Dashboard – Text-to-Sign Avatar View",         "56"),
    ("Figure 18", "Mobile Application – Conversation Screen",         "56"),
    ("Figure 19", "Per-Class Precision-Recall Bar Chart",             "64"),
]
add_table(["Figure No.", "Figure Title", "Page No."], figures)
pb()

# ══════════════════════════════════════════════════════════════════════════════
# LIST OF TABLES
# ══════════════════════════════════════════════════════════════════════════════
heading("LIST OF TABLES", size=14)
tables_list = [
    ("Table 1",  "Comparison of Existing Sign Language Systems",    "23"),
    ("Table 2",  "Use Case Description Table",                      "28"),
    ("Table 3",  "Technologies and Tools Used",                     "29"),
    ("Table 4",  "MongoDB Collections Schema",                      "30"),
    ("Table 5",  "Gesture Category Mapping",                        "35"),
    ("Table 6",  "ISL Dataset Description",                         "35"),
    ("Table 7",  "Hardware and Software Requirements",              "36"),
    ("Table 8",  "CNN–LSTM Layer-wise Architecture",                "39"),
    ("Table 9",  "Hyperparameter Configuration",                    "46"),
    ("Table 10", "ML Feature Engineering Summary",                  "45"),
    ("Table 11", "Implementation Environment Specifications",       "48"),
    ("Table 12", "API Endpoint Summary",                            "49"),
    ("Table 13", "Unit Test Cases",                                 "58"),
    ("Table 14", "Integration Test Cases",                          "59"),
    ("Table 15", "System Load Test Results",                        "60"),
    ("Table 16", "SUS Usability Score Breakdown",                   "61"),
    ("Table 17", "ML Model Training and Evaluation Results",        "62"),
    ("Table 18", "Per-Class Precision-Recall (Top 10 Signs)",       "64"),
    ("Table 19", "Comparative Benchmark vs. Related Systems",       "64"),
]
add_table(["Table No.", "Table Title", "Page No."], tables_list)
pb()

# ══════════════════════════════════════════════════════════════════════════════
# LIST OF ABBREVIATIONS
# ══════════════════════════════════════════════════════════════════════════════
heading("LIST OF ABBREVIATIONS", size=14)
abbrs = [
    ("AI",    "Artificial Intelligence"),
    ("API",   "Application Programming Interface"),
    ("ASL",   "American Sign Language"),
    ("BERT",  "Bidirectional Encoder Representations from Transformers"),
    ("BSL",   "British Sign Language"),
    ("CNN",   "Convolutional Neural Network"),
    ("CTC",   "Connectionist Temporal Classification"),
    ("CV",    "Computer Vision"),
    ("DHH",   "Deaf and Hard-of-Hearing"),
    ("DNN",   "Deep Neural Network"),
    ("FPS",   "Frames Per Second"),
    ("GAN",   "Generative Adversarial Network"),
    ("glTF",  "Graphics Language Transmission Format"),
    ("GPU",   "Graphics Processing Unit"),
    ("HOG",   "Histogram of Oriented Gradients"),
    ("HTTP",  "HyperText Transfer Protocol"),
    ("ISL",   "Indian Sign Language"),
    ("JSON",  "JavaScript Object Notation"),
    ("JWT",   "JSON Web Token"),
    ("LSTM",  "Long Short-Term Memory"),
    ("ML",    "Machine Learning"),
    ("MLP",   "Multi-Layer Perceptron"),
    ("NLP",   "Natural Language Processing"),
    ("POS",   "Part-of-Speech"),
    ("REST",  "Representational State Transfer"),
    ("ReLU",  "Rectified Linear Unit"),
    ("RGB",   "Red Green Blue"),
    ("RNN",   "Recurrent Neural Network"),
    ("ROI",   "Region of Interest"),
    ("Slerp", "Spherical Linear Interpolation"),
    ("SOV",   "Subject–Object–Verb"),
    ("SSD",   "Single Shot MultiBox Detector"),
    ("SUS",   "System Usability Scale"),
    ("SVM",   "Support Vector Machine"),
    ("SVO",   "Subject–Verb–Object"),
    ("TTS",   "Text-to-Speech"),
    ("UI",    "User Interface"),
    ("UML",   "Unified Modeling Language"),
    ("WASM",  "WebAssembly"),
    ("WebGL", "Web Graphics Library"),
    ("WSGI",  "Web Server Gateway Interface"),
]
add_table(["Abbreviation", "Full Form"], abbrs)
pb()

# ── Apply page numbering ──────────────────────────────────────────────────────
add_page_numbers(doc)

doc.save(r"d:\sign_tone_new\SignBridge_Report_V2.docx")
print("Part 1 complete – cover, certificate, acknowledgement, abstract, TOC, figures, tables, abbreviations written.")
print("Saved.")
