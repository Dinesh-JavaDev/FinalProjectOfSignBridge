
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = Document(r"d:\sign_tone_new\SignBridge_Report_V2.docx")

def set_font(run, name="Times New Roman", size=12, bold=False, italic=False):
    run.font.name = name; run.font.size = Pt(size); run.bold = bold; run.italic = italic

def set_ls(p):
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE

def heading(text, size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, sb=12, sa=6):
    p = doc.add_paragraph(); p.alignment = align
    p.paragraph_format.space_before = Pt(sb); p.paragraph_format.space_after = Pt(sa); set_ls(p)
    run = p.add_run(text); set_font(run, size=size, bold=bold); return p

def sub(text, size=12, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, sb=8, sa=4):
    p = doc.add_paragraph(); p.alignment = align
    p.paragraph_format.space_before = Pt(sb); p.paragraph_format.space_after = Pt(sa); set_ls(p)
    run = p.add_run(text); set_font(run, size=size, bold=bold); return p

def body(text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, sb=0, sa=6):
    p = doc.add_paragraph(); p.alignment = align
    p.paragraph_format.space_before = Pt(sb); p.paragraph_format.space_after = Pt(sa); set_ls(p)
    run = p.add_run(text); set_font(run, size=12); return p

def bullet(text):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(3); p.paragraph_format.left_indent = Inches(0.3); set_ls(p)
    run = p.add_run(text); set_font(run, size=12); return p

def pb(): doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER I – INTRODUCTION
# ══════════════════════════════════════════════════════════════════════════════
heading("CHAPTER I\nINTRODUCTION")

sub("1.1 Background and Context")
body(
    "Communication is the cornerstone of human social interaction. It enables the exchange of "
    "ideas, the formation of relationships, the conduct of commerce, and the transmission of "
    "knowledge across generations. For the overwhelming majority of the world's population, "
    "communication occurs effortlessly through spoken and written language. However, for the "
    "approximately 70 million individuals globally who live with significant hearing impairment—a "
    "population roughly equivalent to the entire population of Thailand—conventional verbal "
    "communication remains largely inaccessible. In India alone, the National Association of the "
    "Deaf estimates that 63 million people experience substantial hearing loss, making India home "
    "to one of the largest deaf and hard-of-hearing (DHH) populations in the world."
)
body(
    "Indian Sign Language (ISL) serves as the primary mode of expression for the Indian DHH "
    "community. ISL is a complete, natural language with its own distinct grammar, syntax, and "
    "morphology. It employs manual components—hand shapes, palm orientations, locations relative "
    "to the body, and movement trajectories—as well as non-manual components such as facial "
    "expressions, eyebrow raises, head tilts, and mouth morphemes to convey meaning. ISL is not "
    "a signed transliteration of Hindi or English; it is a linguistically independent language "
    "recognised by the Indian government under the Rights of Persons with Disabilities Act, 2016. "
    "Despite this official recognition, ISL remains largely unknown to the hearing population. "
    "Surveys indicate that fewer than one percent of hearing Indians possess any functional "
    "competency in ISL, creating an invisible but profoundly impactful barrier across daily life."
)
body(
    "The consequences of this communication barrier are documented and severe. In healthcare "
    "settings, DHH patients frequently receive misdiagnoses or inadequate treatment because they "
    "cannot effectively describe their symptoms to medical practitioners who do not know ISL. In "
    "educational institutions, DHH students are often relegated to separate classrooms with limited "
    "curricula because mainstream teachers lack the ability to sign. In legal and law-enforcement "
    "contexts, DHH individuals may be unable to understand their rights or provide testimony without "
    "a certified interpreter, who may not be available in rural areas. In employment, the "
    "communication gap restricts DHH individuals to a narrow range of occupations, contributing to "
    "higher unemployment and lower income levels. These systemic inequities underscore the urgent "
    "need for scalable, automated sign language communication tools."
)
body(
    "Historically, the DHH community has depended on human interpreters to bridge the gap between "
    "signed and spoken language. However, trained sign language interpreters are scarce—the World "
    "Federation of the Deaf estimates a global shortfall of over 500,000 qualified interpreters—and "
    "those who are available command fees that are prohibitive for routine daily interactions. "
    "Furthermore, human interpreters are unavailable around the clock and cannot be present for "
    "spontaneous encounters. Technological alternatives such as closed-captioning services and "
    "text-relay telephone systems address some scenarios but are limited to literate users and do "
    "not support the natural, real-time, face-to-face flow of conversation."
)
body(
    "The emergence of computer vision, deep learning, and natural language processing presents an "
    "unprecedented opportunity to automate sign language interpretation at scale, in real time, and "
    "at negligible marginal cost. Modern lightweight frameworks such as Google's MediaPipe enable "
    "accurate hand-pose estimation at over 30 frames per second on commodity mobile processors, "
    "eliminating the need for expensive depth sensors or cumbersome wearable gloves. Hybrid deep "
    "learning architectures combining CNNs for spatial feature extraction with LSTM networks for "
    "temporal sequence modelling have demonstrated state-of-the-art accuracy on gesture "
    "classification benchmarks. Pre-trained language models such as BERT provide contextual text "
    "understanding that can drive accurate text-to-sign mapping. The convergence of these "
    "technologies makes it feasible to build a bidirectional sign language communication system "
    "that operates on a standard smartphone or laptop without any specialised hardware."
)

sub("1.2 Motivation")
body(
    "The impetus for the SignBridge project arises from the convergence of three realities that "
    "collectively present both a compelling social need and a tractable technical opportunity."
)
body(
    "First, the social exclusion experienced by the DHH community is pervasive and well documented. "
    "The World Health Organization's 2023 World Report on Hearing identifies communication barriers "
    "as the single most significant factor limiting social participation for people with hearing "
    "loss. Studies in the Indian context consistently show that communication barriers lead to "
    "reduced employment opportunities, inferior healthcare outcomes, limited access to higher "
    "education, higher rates of psychological distress and social isolation, and reduced civic "
    "participation. The WHO estimates that unaddressed hearing loss costs the global economy "
    "approximately USD 980 billion annually in lost productivity, educational underachievement, and "
    "social welfare expenditure. An affordable, accessible, and scalable communication tool could "
    "significantly mitigate these costs while improving the quality of life for millions."
)
body(
    "Second, recent advances in lightweight deep learning frameworks have made real-time hand-pose "
    "estimation feasible on commodity hardware. Google's MediaPipe Hands can detect 21 "
    "three-dimensional keypoints on a human hand at over 30 FPS on a mid-range mobile CPU without "
    "GPU acceleration. This capability removes the historical dependency on specialised depth cameras "
    "or costly sensor gloves that have consistently hampered practical deployment of sign language "
    "recognition systems. With MediaPipe, the only hardware requirement is a standard RGB camera—a "
    "component already present in every smartphone, laptop, and tablet."
)
body(
    "Third, despite decades of academic research in sign language recognition, no open-source, "
    "production-ready ISL communication system currently exists that satisfies all of the following "
    "criteria simultaneously: (a) bidirectional, supporting both sign-to-text and text-to-sign; "
    "(b) operates on a standard webcam without specialised sensors; (c) models temporal dynamics "
    "for accurate recognition of dynamic gestures; (d) provides an interactive, animated avatar for "
    "text-to-sign output; and (e) accessible via a cross-platform web and mobile interface. "
    "SignBridge is motivated by the conviction that technology should be a vehicle for inclusion."
)

sub("1.3 Existing System")
body(
    "The landscape of sign language assistive technology has evolved over three decades, progressing "
    "from simple sensor-based prototypes to sophisticated deep-learning systems. However, each "
    "generation of technology has carried forward significant limitations that prevent widespread "
    "real-world deployment. This section examines the principal categories of existing systems."
)
sub("1.3.1 Sensor-Glove Based Systems", size=12, bold=False)
body(
    "The earliest sign language recognition systems relied on instrumented gloves equipped with "
    "flex sensors, accelerometers, and gyroscopes. Systems developed by Fels and Hinton (1993) and "
    "Liang and Ouhyoung (1998) demonstrated high accuracy in controlled environments. However, "
    "data gloves range in cost from USD 200 to over USD 5,000, are fragile, require periodic "
    "calibration, and impose an unnatural constraint on the user. Moreover, gloves capture only "
    "hand articulation and cannot capture facial expressions or body postures that carry critical "
    "grammatical meaning in sign languages."
)
sub("1.3.2 Vision-Based Static Classification Systems", size=12, bold=False)
body(
    "With the advent of affordable RGB cameras, researchers shifted toward vision-based approaches "
    "using skin-colour segmentation, contour analysis, HOG descriptors, and SVM or kNN classifiers. "
    "Systems by Taskiran et al. (2018) achieved 91% accuracy on ASL fingerspelling using HOG+SVM. "
    "However, these approaches treat each video frame in isolation and are incapable of recognising "
    "dynamic signs whose meaning is encoded in movement trajectory. They are also highly sensitive "
    "to illumination changes, complex backgrounds, and skin-tone diversity."
)
sub("1.3.3 Depth-Sensor Based Systems", size=12, bold=False)
body(
    "The Microsoft Kinect enabled skeleton-based sign recognition. Systems by Ohn-Bar and Trivedi "
    "(2014) and Chai et al. (2015) used Random Forests and HMMs on Kinect skeleton streams to "
    "recognise signs with accuracy exceeding 90%. Despite their effectiveness, Kinect-class sensors "
    "have been discontinued, consume significant power, are designed for indoor use only, and do not "
    "provide detailed finger-level joint estimation critical for sign language."
)
sub("1.3.4 Deep-Learning Based Systems", size=12, bold=False)
body(
    "CNNs combined with LSTM networks improved static sign classification accuracy dramatically. "
    "Transfer learning from ImageNet-pretrained models boosted performance with limited training "
    "data. Huang et al. (2018) proposed attention-enhanced CNN–LSTM for continuous Chinese Sign "
    "Language recognition. These models are powerful but demand large annotated datasets and "
    "significant computational resources. Critically, virtually no pre-trained models exist for "
    "ISL, and most require GPU-class hardware for real-time inference."
)
sub("1.3.5 Single-Direction Systems", size=12, bold=False)
body(
    "The overwhelming majority of all existing systems—regardless of input modality or "
    "classification approach—support only the sign-to-text direction. No practical, production-ready "
    "system addresses the reverse direction: converting spoken or written language back into ISL "
    "gestures rendered by an animated avatar. This unidirectionality is perhaps the most critical "
    "limitation of the current state of the art, as it prevents genuine two-way dialogue and limits "
    "the system to a transcription tool rather than a communication bridge."
)

sub("1.4 Disadvantages of Existing System")
body("A critical evaluation of the systems described above reveals a consistent set of limitations:")
bullet("Unidirectionality: The overwhelming majority translate signs to text but offer no mechanism "
       "for hearing users to communicate back in sign, making genuine two-way dialogue impossible.")
bullet("Hardware dependency: High-accuracy systems rely on data gloves or depth sensors that are "
       "expensive, fragile, discontinued, and impractical for spontaneous everyday interactions.")
bullet("Limited vocabulary: Existing models typically cover only the 26-letter alphabet or 20–50 "
       "words, far short of the vocabulary needed for meaningful conversation.")
bullet("Poor temporal modelling: Static image classifiers cannot capture motion dynamics that "
       "distinguish many signs sharing similar hand shapes but differing in movement trajectory.")
bullet("No avatar-based text-to-sign output: The few text-to-sign systems that exist rely on "
       "pre-recorded video clips, which are inflexible and cannot render novel sentences.")
bullet("Environmental sensitivity: HOG-based approaches fail under varying illumination, complex "
       "backgrounds, and diverse skin tones.")
bullet("Language bias: Almost all research targets ASL or European sign languages. ISL differs "
       "fundamentally and cannot be served by models trained on other sign languages.")
bullet("No real-time confidence feedback: Systems do not provide confidence scores, leaving users "
       "unable to judge the reliability of a translation.")
bullet("No cross-platform access: Most systems exist only as desktop research prototypes with "
       "command-line interfaces, lacking web or mobile deployment for end-user access.")
bullet("No multilingual support: Existing systems output in English only, ignoring India's "
       "linguistic diversity of 22 scheduled languages and hundreds of regional dialects.")

sub("1.5 Proposed System")
body(
    "SignBridge proposes a unified, end-to-end solution that simultaneously addresses every "
    "limitation identified in the existing system analysis. The proposed system is a web-and-mobile "
    "accessible, AI-driven, bidirectional sign language communication platform that requires nothing "
    "more than a standard RGB camera available on any modern smartphone or laptop."
)
body(
    "The Sign-to-Text pathway operates as follows. The user performs an ISL gesture in front of "
    "the camera. The camera stream is captured at 30 frames per second and each frame is processed "
    "by the MediaPipe Hands framework, which detects the palm and extracts 21 three-dimensional "
    "skeletal landmarks per hand. These landmarks are normalised relative to the wrist position to "
    "achieve translation invariance. A sliding window of 30 consecutive frames is assembled into a "
    "gesture sample tensor of shape (30, 63). This tensor is fed to a hybrid CNN–LSTM deep learning "
    "model: three one-dimensional convolutional layers extract local spatiotemporal patterns, and two "
    "LSTM layers model long-range temporal dependencies across the full window. A softmax "
    "classification head outputs the predicted sign label and its confidence score. The recognised "
    "text is displayed in the conversation panel and optionally translated and vocalised through "
    "the Google Text-to-Speech engine in six Indian languages."
)
body(
    "The Text-to-Sign pathway operates in the reverse direction. The hearing user types or "
    "dictates an English sentence. The sentence is processed by an NLP pipeline that tokenises it "
    "using the BERT WordPiece tokeniser, lemmatises content words via spaCy, removes function words "
    "that have no ISL equivalent, disambiguates polysemous words using BERT contextual embeddings, "
    "and reorders the remaining content words from English SVO to ISL SOV structure. The resulting "
    "ordered gloss sequence is transmitted to the browser client, which retrieves pre-authored "
    "animation clips for each gloss and plays them sequentially on a rigged Three.js WebGL humanoid "
    "avatar with smooth cross-fade transitions."
)
body(
    "The complete backend is implemented in Python using the Flask microframework and exposes a "
    "RESTful API consumed by both a responsive browser-based dashboard and an Android companion "
    "application. All persistent data—user profiles, conversation sessions, gesture training "
    "samples, vocabulary glossaries, and model metadata—are stored in a MongoDB NoSQL document "
    "database. The system supports administrative workflows for vocabulary expansion and model "
    "retraining, enabling the sign vocabulary to grow over time without developer intervention."
)

sub("1.6 Advantages of Proposed System")
bullet("Bidirectional communication: Supports both sign-to-text and text-to-sign within a single "
       "integrated platform, enabling genuine two-way conversation.")
bullet("Hardware-agnostic: Requires only a standard RGB webcam; no depth sensors, data gloves, "
       "or specialised hardware needed.")
bullet("Temporal modelling: The CNN–LSTM hybrid captures both spatial hand shapes and temporal "
       "motion dynamics, distinguishing visually similar signs differing only in movement.")
bullet("ISL-specific training: The model is trained exclusively on a curated ISL dataset, not "
       "ASL or another foreign sign language.")
bullet("Procedural avatar: The Three.js skeletal avatar renders signs programmatically, enabling "
       "animation of novel sentences without pre-recorded video clips.")
bullet("Multilingual output: Recognised signs can be translated and vocalised in six Indian "
       "languages, addressing India's linguistic diversity.")
bullet("Real-time performance: End-to-end latency under 120 ms ensures natural conversational pacing.")
bullet("Confidence scoring: Each recognition result is accompanied by a confidence percentage, "
       "allowing users to gauge translation reliability.")
bullet("Cross-platform: Accessible via any modern web browser and a dedicated Android application.")
bullet("Extensible vocabulary: Administrators can capture new gesture samples and retrain the "
       "model through the web interface without code changes.")
bullet("Cloud-deployable: The REST API architecture enables deployment on any cloud platform and "
       "integration with third-party accessibility tools.")

sub("1.7 Problem Statement")
body(
    "Despite significant advances in machine learning, computer vision, and natural language "
    "processing, no existing system provides a production-ready, open, bidirectional Indian Sign "
    "Language communication platform that simultaneously satisfies the requirements of real-time "
    "performance, webcam-only operation, temporal dynamic modelling, avatar-based text-to-sign "
    "output, multilingual speech synthesis, and cross-platform web and mobile accessibility. The "
    "absence of such a system perpetuates the communication barrier experienced by India's 63 "
    "million DHH individuals, contributing to measurable disparities in healthcare access, "
    "educational attainment, employment, and social participation. SignBridge addresses this gap by "
    "designing, implementing, and evaluating an integrated bidirectional ISL communication platform "
    "built on a hybrid CNN–LSTM recognition model, a BERT-augmented text-to-gloss NLP pipeline, "
    "and a procedural Three.js avatar, all exposed through a RESTful API and accessible via "
    "web and mobile clients."
)

sub("1.8 Objectives")
body("The primary objectives of the SignBridge project are enumerated below:")
bullet("Design and implement a real-time ISL gesture recognition system using a standard RGB "
       "webcam, achieving recognition accuracy exceeding 92% across a 100-sign vocabulary.")
bullet("Develop a CNN–LSTM hybrid deep learning model capable of capturing both spatial hand shape "
       "features and temporal motion dynamics for robust dynamic gesture classification.")
bullet("Implement MediaPipe Hands as the keypoint extraction engine to produce compact, "
       "semantically rich 63-element feature vectors per frame, eliminating dependency on sensors.")
bullet("Design and build a text-to-sign conversion pipeline that maps arbitrary English sentences "
       "to ordered ISL gloss sequences using BERT tokenisation, spaCy NLP, and ISL grammar rules.")
bullet("Render translated ISL glosses as smooth, anatomically plausible skeletal animations using "
       "a Three.js WebGL avatar with cross-faded transitions between signs.")
bullet("Integrate multilingual translation and text-to-speech synthesis supporting six Indian "
       "languages (Hindi, Tamil, Telugu, Malayalam, Kannada, Bengali).")
bullet("Build a cross-platform user interface comprising a responsive browser-based dashboard "
       "and an Android mobile application with real-time camera access and a bilingual conversation log.")
bullet("Deploy the system backend as a RESTful API on a cloud platform, enabling seamless "
       "integration with third-party accessibility tools and educational platforms.")
bullet("Curate and publish an ISL gesture dataset of 10,000 labelled samples across 100 signs, "
       "recorded from 15 diverse volunteers, to support future ISL research.")
bullet("Conduct comprehensive testing—including unit, integration, system, and usability "
       "evaluations with DHH participants—to validate practical utility.")

sub("1.9 Scope of the Project")
body(
    "The scope of the SignBridge project encompasses the full software development lifecycle from "
    "requirements analysis through design, implementation, testing, and deployment documentation. "
    "The system handles isolated (non-continuous) ISL signs; continuous sentence-level signing, "
    "where the user strings together multiple signs without pausing, is identified as a future "
    "enhancement. The current vocabulary covers 100 of the most commonly used ISL signs spanning "
    "greetings, questions, emergency phrases, daily verbs, adjectives, numerals, pronouns, and "
    "common nouns."
)
body(
    "The sign-to-text pathway processes single-hand gestures; two-handed bimanual signs are "
    "outside the current scope. The text-to-sign pathway handles simple and compound English "
    "sentences; complex nested clauses and idiomatic expressions that lack direct ISL equivalents "
    "are flagged for fingerspelling. The mobile client targets Android 10 and above; iOS support "
    "is deferred to a future release. The system is designed to operate in indoor environments "
    "with adequate lighting; extreme low-light conditions and outdoor direct-sunlight scenarios "
    "are excluded from the performance guarantees of the current version."
)
body(
    "From a research perspective, the scope includes the development, training, and evaluation of "
    "the CNN–LSTM recognition model and the BERT-based NLP pipeline. The project does not claim "
    "to address the full linguistic complexity of ISL, which includes non-manual markers (facial "
    "expressions, body posture) and classifier predicates; these are acknowledged limitations "
    "and identified avenues for future research."
)

pb()
doc.save(r"d:\sign_tone_new\SignBridge_Report_V2.docx")
print("Part 2 saved – Chapter I (Introduction, Existing/Proposed System, Objectives) complete.")
