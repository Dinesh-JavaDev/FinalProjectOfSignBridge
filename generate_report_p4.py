
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = Document(r"d:\sign_tone_new\SignBridge_Report_V2.docx")

def sf(run, sz=12, bold=False, italic=False):
    run.font.name="Times New Roman"; run.font.size=Pt(sz); run.bold=bold; run.italic=italic

def ls(p): p.paragraph_format.line_spacing_rule=WD_LINE_SPACING.ONE_POINT_FIVE

def H(text, sz=14):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before=Pt(12); p.paragraph_format.space_after=Pt(6); ls(p)
    r=p.add_run(text); sf(r,sz,True); return p

def S(text, sz=12, bold=True):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before=Pt(8); p.paragraph_format.space_after=Pt(4); ls(p)
    r=p.add_run(text); sf(r,sz,bold); return p

def B(text):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(6); ls(p)
    r=p.add_run(text); sf(r,12); return p

def BL(text):
    p=doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after=Pt(3); p.paragraph_format.left_indent=Inches(0.3); ls(p)
    r=p.add_run(text); sf(r,12); return p

def T(headers, rows, cap=None, num=""):
    if cap:
        cp=doc.add_paragraph(); cp.alignment=WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before=Pt(8); cp.paragraph_format.space_after=Pt(4); ls(cp)
        cr=cp.add_run(f"Table {num}: {cap}"); sf(cr,12,True)
    t=doc.add_table(rows=1+len(rows), cols=len(headers))
    t.style='Table Grid'; t.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,h in enumerate(headers):
        c=t.rows[0].cells[i]; c.text=""
        r=c.paragraphs[0].add_run(h); sf(r,11,True)
        c.paragraphs[0].alignment=WD_ALIGN_PARAGRAPH.CENTER
        tc=c._tc; tcPr=tc.get_or_add_tcPr()
        shd=OxmlElement('w:shd'); shd.set(qn('w:fill'),'D9D9D9'); shd.set(qn('w:val'),'clear'); tcPr.append(shd)
    for ri,rd in enumerate(rows):
        for ci,v in enumerate(rd):
            c=t.rows[ri+1].cells[ci]; c.text=""
            r=c.paragraphs[0].add_run(str(v)); sf(r,11)
            c.paragraphs[0].alignment=WD_ALIGN_PARAGRAPH.LEFT
    return t

def PB(): doc.add_page_break()

# ═══════════════════════════════════════════════════════════════════
# CHAPTER III – SYSTEM ANALYSIS AND DESIGN
# ═══════════════════════════════════════════════════════════════════
H("CHAPTER III\nSYSTEM ANALYSIS AND DESIGN")

S("3.1 System Architecture")
B("The SignBridge system is architected as a modular, four-tier distributed application designed "
  "to provide real-time, bidirectional communication between deaf and hearing individuals. The "
  "architecture prioritises low-latency inference, cross-platform accessibility, and high "
  "modularity so that individual components—such as the recognition model or the animation "
  "engine—can be updated independently without affecting overall system stability.")
B("The design follows well-established software engineering principles: separation of concerns "
  "ensures each tier handles a distinct responsibility; loose coupling between tiers via "
  "RESTful HTTP and WebSocket interfaces enables independent scalability; and stateless API "
  "design ensures horizontal scalability on cloud infrastructure. Figure 1 illustrates the "
  "high-level architectural overview and Figure 2 provides the four-tier layered breakdown.")

S("3.1.1 Presentation Layer (Client Tier)", sz=12, bold=False)
B("The Presentation Layer is responsible for all user interaction. It comprises two client "
  "applications: a web-based dashboard and an Android mobile application. The web dashboard "
  "is built using React.js as a single-page application (SPA), enabling responsive layout "
  "across desktop, tablet, and mobile browsers. The Three.js WebGL engine is embedded within "
  "the dashboard for real-time 3D avatar rendering. The Android client uses the CameraX "
  "Jetpack library for efficient frame capture and a WebSocket client for low-latency "
  "bidirectional data exchange with the server.")

S("3.1.2 Application Layer (API Tier)", sz=12, bold=False)
B("Implemented using the Flask microframework, the Application Layer acts as the system "
  "orchestrator. It manages user sessions, authentication via JSON Web Tokens (JWT), and "
  "the routing of data between clients and intelligence engines. It exposes a RESTful API "
  "for standard CRUD operations and model inference requests, and a WebSocket gateway "
  "implemented via Flask-SocketIO for real-time video frame processing. All API responses "
  "are serialised as JSON. Rate limiting and CORS policies are enforced at this layer.")

S("3.1.3 Intelligence Layer (Computation Tier)", sz=12, bold=False)
B("The Intelligence Layer is the computational core of SignBridge. It hosts: (1) the "
  "MediaPipe Hands landmark extraction pipeline, (2) the CNN–LSTM gesture recognition model "
  "served via TensorFlow/Keras, (3) the BERT-based NLP pipeline for text-to-gloss translation, "
  "and (4) the animation keyframe compiler that converts gloss sequences to bone-rotation "
  "JSON payloads. This layer is designed to maintain end-to-end inference within 100 ms "
  "using optimised TensorFlow Lite model quantisation.")

S("3.1.4 Data Layer (Persistence Tier)", sz=12, bold=False)
B("SignBridge uses MongoDB as its primary data store due to its flexible document model, "
  "which accommodates the variable-length landmark arrays generated by gesture recordings "
  "without complex schema migrations. Model weight files are stored in the server filesystem "
  "and referenced by metadata records in MongoDB. Redis is used as an in-memory cache for "
  "frequently accessed glossary mappings, reducing database round-trip latency by up to 80%.")

S("3.2 Data Flow Diagram")
B("The data flow within SignBridge is divided into two primary pipelines: Sign-to-Text and "
  "Text-to-Sign. These pipelines operate concurrently but are logically distinct.")
B("Sign-to-Text Pipeline: (1) Raw video frames are captured at 30 FPS by the client camera. "
  "(2) Frames are sent to the server via WebSocket in JPEG-compressed format. (3) The "
  "MediaPipe module extracts 21 landmarks per frame, producing a 63-element vector. "
  "(4) Vectors are buffered into a 30-frame sliding window. (5) The CNN–LSTM model classifies "
  "the window and outputs a sign label with confidence score. (6) The recognised text is "
  "broadcast to the conversation panel and simultaneously sent to the Translation + TTS "
  "module for multilingual voice output. (7) The hearing user receives both text and audio.")
B("Text-to-Sign Pipeline: (1) The hearing user types or dictates an English sentence. "
  "(2) The NLP module tokenises, lemmatises, filters stop words, and reorders to ISL SOV. "
  "(3) Each gloss is looked up in the MongoDB Glossary collection to retrieve its animation ID. "
  "(4) Bone-rotation keyframe JSON payloads are retrieved from the animation library. "
  "(5) The client's Three.js AnimationMixer plays each clip sequentially with Slerp "
  "cross-fading. (6) The DHH user watches the avatar perform the corresponding signs.")

S("3.3 Use Case Diagram and Description")
B("Use case analysis identified the core interactions between users and the system. "
  "The primary actors are the DHH User, the Hearing User, and the System Administrator. "
  "Table 2 provides a detailed description of all identified use cases.")

T(["Use Case ID","Actor","Name","Description","Pre-condition","Post-condition"],
  [("UC-01","DHH User","Sign Recognition","Perform ISL gesture captured by webcam for real-time translation to text","Camera active, user logged in","Sign text displayed in conversation panel"),
   ("UC-02","Hearing User","Text-to-Sign","Type or dictate English sentence; system animates ISL on avatar","Dashboard loaded","Avatar performs ISL animation sequence"),
   ("UC-03","DHH User","View Avatar Animation","View avatar animating the hearing user's typed message","Text-to-Sign request sent","Signs rendered on 3D avatar"),
   ("UC-04","Hearing User","Audio Translation","Listen to translated voice output in selected Indian language","Sign recognized","Audio played via TTS engine"),
   ("UC-05","Both Users","Conversation Log","Review bilingual conversation history in current session","Session active","Log updated with timestamped entries"),
   ("UC-06","Admin","Add New Sign","Capture and label new gesture samples for vocabulary expansion","Admin login successful","New samples saved in Gestures collection"),
   ("UC-07","Admin","Retrain Model","Trigger model retraining pipeline with new collected samples","Min 100 new samples available","Updated model deployed to Intelligence Layer"),
   ("UC-08","All Users","Register/Login","Create account or authenticate to access personalised features","Internet connection active","JWT issued; user session started"),
   ("UC-09","DHH User","Select Language","Choose preferred output language for TTS synthesis","Session active","TTS language preference saved to profile"),
  ],
  cap="Use Case Description Table", num="2")

S("3.4 Technologies and Tools Used")
B("The technology stack was selected based on performance benchmarks, community support, "
  "licensing terms, and suitability for real-time on-device and cloud deployment. Table 3 "
  "summarises the primary tools and technologies.")

T(["Tool / Technology","Version","Category","Rationale"],
  [("Python","3.10.12","Backend & ML","Rich ML ecosystem; MediaPipe, TensorFlow, spaCy support."),
   ("Flask","2.3","Web Framework","Lightweight microframework; ideal for REST + WebSocket APIs."),
   ("Flask-SocketIO","5.3","Real-time Comm.","Enables WebSocket for low-latency frame streaming."),
   ("MediaPipe Hands","0.10","CV Pipeline","Production-quality 21-point 3D hand landmark extraction."),
   ("TensorFlow / Keras","2.13","Deep Learning","Industry standard for CNN–LSTM model training."),
   ("MongoDB","6.0","NoSQL Database","Flexible schema for landmark vectors and session data."),
   ("Redis","7.0","In-memory Cache","Caches glossary lookups; reduces DB latency by ~80%."),
   ("Three.js","r155","3D Rendering","WebGL engine for procedural skeletal avatar animation."),
   ("React.js","18.2","Web Frontend","Component-based SPA for responsive web dashboard."),
   ("spaCy","3.6","NLP","POS tagging and dependency parsing for gloss reordering."),
   ("Transformers (HF)","4.31","NLP","BERT tokeniser for contextual word disambiguation."),
   ("gTTS / Google TTS","2.3","Voice Synthesis","Multilingual TTS supporting 6 Indian languages."),
   ("Gunicorn","21.2","WSGI Server","High-performance production server for Flask app."),
   ("Docker","24.0","Containerisation","Reproducible deployment across dev/staging/prod."),
  ],
  cap="Technologies and Tools Used", num="3")

S("3.5 Database Design")
B("SignBridge adopts a NoSQL approach using MongoDB to handle the unstructured and "
  "semi-structured data generated by gesture landmark sequences. Unlike traditional RDBMS, "
  "MongoDB's document model allows storage of landmark arrays of varying lengths and "
  "additional metadata without complex joins or schema migrations. The database is organised "
  "into five primary collections as detailed in Table 4.")

T(["Collection","Purpose","Key Fields","Indexes"],
  [("users","Authentication & profiles","_id, email, password_hash, role, lang_pref, created_at","email (unique)"),
   ("gestures","Training dataset store","_id, label, landmark_vectors[], volunteer_id, env_condition, timestamp","label, timestamp"),
   ("glossary","NLP mapping dictionary","_id, english_word, synonyms[], isl_gloss, animation_id, pos_tag","english_word (unique)"),
   ("sessions","Conversation logs","_id, participants[], messages[{role,text,sign,ts}], created_at","participants, created_at"),
   ("models","ML model registry","_id, version, accuracy, f1_score, file_path, trained_at, is_active","is_active"),
  ],
  cap="MongoDB Collections Schema", num="4")

B("Referential integrity is enforced at the application layer. The gestures collection "
  "references the users collection via volunteer_id; sessions references users via "
  "participants[]. The is_active flag in the models collection ensures only one model "
  "version serves inference at a time, with atomic flag swaps enabling zero-downtime "
  "model updates.")

S("3.6 Module Descriptions")
B("The system logic is encapsulated within eight highly cohesive modules, each handling "
  "a specific stage of the communication pipeline and exposing well-defined interfaces "
  "to adjacent modules.")

S("3.6.1 Frame Acquisition Module", sz=12, bold=False)
B("This module manages the ingestion of video streams from the user's camera. On the "
  "client side, it uses the browser MediaDevices API (getUserMedia) or Android CameraX "
  "to capture frames at 30 FPS at 640×480 resolution. Frames are compressed to JPEG "
  "at 80% quality before transmission to reduce bandwidth consumption. On the server "
  "side, OpenCV decodes received JPEG frames. The module applies horizontal mirroring "
  "(to correct the selfie-view flip), adaptive histogram equalisation (CLAHE) for "
  "brightness normalisation, and Gaussian blur (σ=1) for noise suppression before "
  "handing frames to the Extraction Module.")

S("3.6.2 MediaPipe Extraction Module", sz=12, bold=False)
B("The Extraction Module leverages the MediaPipe Hands solution to identify 21 "
  "three-dimensional keypoints per hand. For every frame the module produces a "
  "63-element array (21 points × 3 coordinates: X, Y, Z). When no hand is detected "
  "(e.g., during transition between signs), the module inserts a zero-vector placeholder "
  "to maintain the temporal structure of the sliding window. The Z coordinate provides "
  "relative depth information critical for distinguishing signs where fingers overlap "
  "from the camera's perspective.")

S("3.6.3 Landmark Normalisation Module", sz=12, bold=False)
B("Raw landmark coordinates are expressed in pixel space relative to the image frame "
  "and therefore vary with the user's distance from the camera and hand position. The "
  "Normalisation Module applies three transformations to achieve invariance: "
  "(1) Translation normalisation — all coordinates are re-expressed relative to the "
  "wrist landmark (point 0), so the wrist always lies at the origin; "
  "(2) Scale normalisation — all coordinates are divided by the maximum Euclidean "
  "distance from the wrist to any other landmark in the frame, making the representation "
  "scale-invariant; "
  "(3) Velocity augmentation — the frame-to-frame difference vector is appended to "
  "the normalised coordinates, yielding a 126-element feature vector per frame that "
  "captures both instantaneous hand configuration and motion velocity.")

S("3.6.4 CNN–LSTM Recognition Module", sz=12, bold=False)
B("This module implements the gesture classifier. It maintains a First-In-First-Out (FIFO) "
  "circular buffer of the last 30 normalised feature vectors. When the buffer is full, "
  "the buffered tensor of shape (30, 63) is fed into the hybrid CNN–LSTM model. "
  "The CNN component extracts spatial hand-shape features; the LSTM layers model the "
  "temporal trajectory. The output is a softmax probability distribution over 100 sign "
  "classes. A prediction is committed only if the maximum probability exceeds a "
  "configurable confidence threshold (default 85%), preventing jitter in the output "
  "during transition frames between signs.")

S("3.6.5 Text-to-Gloss NLP Module", sz=12, bold=False)
B("The NLP Module transforms English sentences into ordered ISL gloss sequences. "
  "Processing proceeds through five stages: (1) BERT tokenisation for subword-level "
  "encoding; (2) spaCy POS tagging and dependency parsing to identify grammatical roles; "
  "(3) stop-word filtering to remove articles, auxiliary verbs, and prepositions without "
  "ISL equivalents; (4) lemmatisation to reduce inflected words to their base forms; "
  "and (5) SOV reordering — subjects are placed first, followed by objects and their "
  "modifiers, with verbs placed last, in accordance with ISL grammar. Words not found "
  "in the glossary are flagged for fingerspelling.")

S("3.6.6 3D Avatar Animation Module", sz=12, bold=False)
B("Built with Three.js r155, this module renders the visual output for Text-to-Sign "
  "communication. A rigged, gender-neutral humanoid avatar model in glTF 2.0 format "
  "is loaded at page initialisation. Each ISL gloss triggers retrieval of a pre-authored "
  "animation clip (a sequence of quaternion bone rotations at 30 FPS) from the animation "
  "library JSON. The Three.js AnimationMixer cross-fades between consecutive clips using "
  "Spherical Linear Interpolation (Slerp) with a 0.2-second blend window, ensuring "
  "anatomically plausible, natural-looking sign transitions. A neutral 'rest pose' clip "
  "is inserted between signs to prevent unnatural direct transitions.")

S("3.6.7 Voice Synthesis & Translation Module", sz=12, bold=False)
B("For the Sign-to-Speech direction, this module integrates the Google Translate API and "
  "gTTS (Google Text-to-Speech). Once a sign is recognised (e.g., 'Hello'), the module "
  "checks the user's language preference stored in their MongoDB profile and translates "
  "the recognised text to the target language (e.g., Hindi: 'नमस्ते'). An MP3 audio "
  "stream is generated and played on the hearing user's device, providing a voice for "
  "the DHH signer. Audio caching ensures that frequently recognised signs do not incur "
  "repeated API calls.")

S("3.6.8 Administrative Dataset Module", sz=12, bold=False)
B("This module provides a secure, role-gated interface for administrators to expand the "
  "system's vocabulary. It allows recording of new gesture samples through the camera "
  "interface, labelling them with a sign name, previewing the captured landmark skeleton "
  "for quality assurance, and performing bulk exports to JSON format for offline analysis. "
  "The module also includes a retraining trigger that queues a background Celery task "
  "to fine-tune the CNN–LSTM model on the newly added samples and promotes the new model "
  "version to production upon validation.")

S("3.7 Dataset Description")
B("The accuracy of the SignBridge system depends heavily on the quality and diversity of "
  "the training data. A curated ISL dataset was constructed specifically for this project, "
  "as existing publicly available datasets were found to be either too small for the target "
  "vocabulary, restricted to static fingerspelling, or lacking in temporal motion detail "
  "required for dynamic sign recognition.")
B("The dataset comprises 10,000 samples across 100 distinct ISL signs. Each sample is a "
  "sequence of 30 frames of normalised MediaPipe landmarks, representing approximately "
  "one second of signing at 30 FPS. Each sign was recorded from 15 different volunteers "
  "to ensure robustness against variations in hand size, skin tone, signing speed, and "
  "individual style. Data collection sessions were conducted in five different environments "
  "(bright office, dim room, outdoor shade, room with window backlighting, and under "
  "fluorescent lighting) to maximise environmental diversity.")

T(["Category","No. of Signs","Samples","Example Signs"],
  [("Basic Greetings","10","1,000","Hello, Welcome, Sorry, Thank You, Good Morning, Please"),
   ("Emergency Phrases","10","1,000","Help, Doctor, Police, Medicine, Fire, Danger, Stop"),
   ("Everyday Verbs","30","3,000","Eat, Drink, Go, Come, Sleep, Read, Write, Run, Give"),
   ("Numbers (0–9)","10","1,000","Zero, One, Two, Three, Four, Five, Six, Seven, Eight, Nine"),
   ("Pronouns & Questions","10","1,000","I, You, He, She, We, Who, What, Where, When, Why"),
   ("Common Nouns","30","3,000","Water, Food, Home, Family, School, Hospital, Bus, Work"),
  ],
  cap="ISL Dataset Description", num="6")

B("Data augmentation was applied to improve generalisation: (1) temporal jitter — randomly "
  "shifting the 30-frame window by ±2 frames; (2) spatial noise — adding Gaussian noise "
  "with σ=0.01 to landmark coordinates; and (3) speed perturbation — stretching or "
  "compressing the sequence by ±15% via linear interpolation. Augmentation tripled the "
  "effective dataset size to approximately 30,000 samples.")

S("3.8 System Requirements")
B("Table 7 details the minimum and recommended hardware and software requirements for "
  "running the SignBridge system.")

T(["Component","Minimum Requirement","Recommended"],
  [("Processor","Intel Core i5 / AMD Ryzen 5 (4 cores)","Intel Core i7-12th Gen / Apple M2"),
   ("RAM","8 GB DDR4","16 GB DDR5"),
   ("Storage","256 GB SSD (10 GB for app)","512 GB SSD"),
   ("Camera","720p RGB webcam @ 30 FPS","1080p webcam or built-in laptop camera"),
   ("GPU","Not required for inference","NVIDIA RTX 3060+ for model training"),
   ("OS","Windows 10 / Ubuntu 20.04 / macOS 12","Windows 11 / Ubuntu 22.04 / macOS 14"),
   ("Browser","Chrome 100+ / Firefox 95+ (WebGL)","Chrome 120+ with hardware acceleration"),
   ("Python","3.9+","3.10.12"),
   ("Android (Mobile)","Android 10 (API 29)","Android 13 (API 33)"),
   ("Internet","Required for TTS & Translation API","100 Mbps+ for low-latency WebSocket"),
  ],
  cap="Hardware and Software Requirements", num="7")

PB()
doc.save(r"d:\sign_tone_new\SignBridge_Report_V2.docx")
print("Part 4 saved – Chapter III complete.")
