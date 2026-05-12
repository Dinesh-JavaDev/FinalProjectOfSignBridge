
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = Document(r"d:\sign_tone_new\SignBridge_Report_V2.docx")

def sf(run, sz=12, bold=False):
    run.font.name="Times New Roman"; run.font.size=Pt(sz); run.bold=bold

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
# CHAPTER IV – ML MODELS AND ALGORITHMS
# ═══════════════════════════════════════════════════════════════════
H("CHAPTER IV\nML MODELS AND ALGORITHMS")

S("4.1 CNN–LSTM Gesture Recognition Model")
B("The gesture recognition component of SignBridge is built upon a hybrid neural network "
  "architecture that combines one-dimensional Convolutional Neural Networks (1D-CNNs) and "
  "Long Short-Term Memory (LSTM) layers. This spatio-temporal design is essential for sign "
  "language recognition because the semantic meaning of a gesture is encoded in two "
  "inseparable dimensions: the spatial configuration of the hand in any given frame, and "
  "the temporal evolution of that configuration across successive frames. No single-frame "
  "classifier can capture both dimensions simultaneously.")
B("The choice of 1D-CNNs rather than 2D-CNNs is a deliberate design decision driven by "
  "the use of pre-extracted MediaPipe keypoint vectors rather than raw pixel images. "
  "A 2D-CNN applied to raw frames must learn to locate and describe the hand from scratch "
  "within a 640×480 image, requiring millions of parameters and GPU-class hardware for "
  "real-time inference. By contrast, a 1D-CNN applied to a 63-element landmark vector "
  "operates on a representation that has already been reduced to the semantically relevant "
  "information by MediaPipe, requiring fewer than 100,000 parameters and running comfortably "
  "on a standard laptop CPU in under 74 milliseconds per prediction.")

S("4.1.1 Spatial Feature Extraction via 1D Convolution", sz=12, bold=False)
B("The input to the model is a tensor of shape (30, 63), representing 30 consecutive frames "
  "each described by a 63-element normalised landmark vector. Three stacked 1D convolutional "
  "layers process this tensor along the feature dimension. The first Conv1D layer uses 64 "
  "filters of kernel size 3, learning to detect basic spatial relationships between adjacent "
  "landmarks—such as the relative positioning of fingertips and knuckles that characterise "
  "specific hand shapes. The second Conv1D layer uses 128 filters, learning higher-level "
  "spatial abstractions such as whether the hand is open or closed, and whether the thumb "
  "is extended. Each convolutional layer is followed by Batch Normalisation for training "
  "stability and a Dropout layer (rate=0.2) for regularisation.")

S("4.1.2 Temporal Modelling via Stacked LSTM", sz=12, bold=False)
B("After the convolutional feature extraction, a MaxPooling1D layer reduces the temporal "
  "dimension by 2, condensing the 30-frame sequence to 15 representative temporal steps "
  "while preserving the most salient features. The pooled feature sequence is then passed "
  "to two stacked LSTM layers. LSTMs are a specialised variant of Recurrent Neural Networks "
  "designed to model long-range sequential dependencies without suffering from the vanishing "
  "gradient problem that affects vanilla RNNs.")
B("Each LSTM cell maintains two internal state vectors: the hidden state h(t), which "
  "carries short-term information from the previous time step, and the cell state C(t), "
  "which carries long-term context across the entire sequence. Three learnable gate "
  "mechanisms control information flow: the forget gate determines what proportion of the "
  "previous cell state to retain; the input gate determines what new information from the "
  "current step to incorporate; and the output gate determines what portion of the cell "
  "state to expose as the hidden state. This gating mechanism allows the model to "
  "selectively remember the beginning of a sign's trajectory when classifying its end, "
  "which is critical for signs that differ only in their preparatory movement.")
B("The first LSTM layer has 128 units and returns the full sequence of hidden states "
  "(return_sequences=True), enabling the second LSTM layer to model relationships across "
  "all 15 temporal steps. The second LSTM layer has 64 units and returns only the final "
  "hidden state, which encodes a compact representation of the entire gesture sequence.")

S("4.1.3 Classification Head", sz=12, bold=False)
B("The final LSTM hidden state is passed to a fully connected Dense layer with 64 units "
  "and ReLU activation, which performs the final non-linear transformation before "
  "classification. A second Dense layer with 100 units and softmax activation produces "
  "the output probability distribution over the 100-sign vocabulary. The predicted sign "
  "is the class with the highest softmax probability, and the confidence score is that "
  "maximum probability value. Table 8 summarises the complete layer-wise architecture.")

T(["Layer","Type","Filters/Units","Kernel","Activation","Output Shape","Parameters"],
  [("Input","Input","-","-","-","(None,30,63)","0"),
   ("Conv1D-1","1D Convolution","64","3","ReLU","(None,30,64)","12,352"),
   ("BatchNorm-1","Batch Norm","-","-","-","(None,30,64)","256"),
   ("Dropout-1","Dropout (0.2)","-","-","-","(None,30,64)","0"),
   ("Conv1D-2","1D Convolution","128","3","ReLU","(None,30,128)","24,704"),
   ("BatchNorm-2","Batch Norm","-","-","-","(None,30,128)","512"),
   ("MaxPool1D","Max Pooling","2","-","-","(None,15,128)","0"),
   ("Dropout-2","Dropout (0.2)","-","-","-","(None,15,128)","0"),
   ("LSTM-1","LSTM (seq=True)","128","-","Tanh+Sigmoid","(None,15,128)","131,584"),
   ("LSTM-2","LSTM (seq=False)","64","-","Tanh+Sigmoid","(None,64)","49,408"),
   ("Dense-1","Fully Connected","64","-","ReLU","(None,64)","4,160"),
   ("Dropout-3","Dropout (0.3)","-","-","-","(None,64)","0"),
   ("Dense-Out","Fully Connected","100","-","Softmax","(None,100)","6,500"),
  ],
  cap="CNN–LSTM Layer-wise Architecture", num="8")
B("Total trainable parameters: 229,476 (~0.9 MB). Model file size on disk: 1.85 MB "
  "(including optimizer state). Inference time on Intel Core i7-12700H (CPU only): 74 ms "
  "per 30-frame window, corresponding to a maximum throughput of approximately 13 "
  "predictions per second—sufficient for smooth real-time recognition.")

S("4.2 MediaPipe Hand Landmark Extraction")
B("MediaPipe Hands is the perceptual front-end of SignBridge. It operates as a two-stage "
  "neural network pipeline. In the first stage, a Single Shot MultiBox Detector (SSD) "
  "based palm detection model identifies the bounding box of the hand within the full "
  "camera frame. This detection runs only once on the first frame and on frames where "
  "hand tracking is lost; for subsequent frames, the detected hand box is tracked using "
  "a lightweight re-identification model, reducing computational load.")
B("In the second stage, a hand landmark regression model takes the cropped hand region "
  "and predicts the normalised (x, y, z) coordinates of 21 anatomical keypoints in a "
  "single forward pass. The 21 keypoints correspond to: the wrist (point 0); four joints "
  "on each finger (MCP, PIP, DIP, and fingertip); and the thumb base (CMC). The Z "
  "coordinate is expressed relative to the wrist and represents approximate depth — "
  "a positive Z indicates the landmark is further from the camera than the wrist, "
  "and a negative Z indicates it is closer.")
B("For the purposes of SignBridge, only the dominant hand landmarks are used (21 points × "
  "3 coordinates = 63 values per frame). In frames where no hand is detected — typically "
  "during inter-sign transitions — the module inserts a zero vector to maintain the "
  "fixed-length sliding window structure required by the CNN–LSTM model. The complete "
  "MediaPipe pipeline runs at 30–35 FPS on a mid-range laptop CPU, leaving sufficient "
  "headroom for the CNN–LSTM inference to complete within the 100 ms latency budget.")

S("4.2.1 Landmark Normalisation Workflow", sz=12, bold=False)
B("Raw landmark coordinates are expressed in pixel space and vary with the user's distance "
  "from the camera. The following normalisation pipeline is applied to each frame's "
  "landmark vector before it enters the CNN–LSTM model:")
BL("Step 1 – Translation: Subtract wrist coordinates (point 0) from all 21 landmarks. "
   "This moves the wrist to the coordinate origin, making the representation invariant "
   "to hand position within the frame.")
BL("Step 2 – Scale: Divide all translated coordinates by the maximum absolute value "
   "across all coordinates in the frame. This constrains all values to [−1, 1], making "
   "the representation invariant to the user's distance from the camera.")
BL("Step 3 – Flatten: Reshape the 21×3 array into a 63-element flat vector for input "
   "to the CNN–LSTM model.")
BL("Step 4 – Velocity Augmentation (optional): Compute the element-wise difference "
   "between the current and previous frame's normalised vector to obtain a velocity "
   "vector, which is concatenated to produce a 126-element feature vector. This variant "
   "is used in the ablation study described in Chapter VI.")

S("4.3 Text-to-Gloss NLP Pipeline")
B("The Text-to-Sign conversion cannot be achieved through simple word-for-sign dictionary "
  "lookup because ISL and English have fundamentally different grammatical structures. "
  "ISL follows a Subject–Object–Verb (SOV) word order, while English uses "
  "Subject–Verb–Object (SVO). Additionally, ISL omits many function words (articles, "
  "copulas, prepositions) that carry no independent meaning when expressed through sign. "
  "The SignBridge NLP pipeline automates the English-to-ISL-gloss transformation through "
  "five sequential processing stages.")

S("4.3.1 Stage 1 – BERT Tokenisation and Contextual Encoding", sz=12, bold=False)
B("The input English sentence is first tokenised using the BERT WordPiece tokeniser "
  "(bert-base-uncased), which splits words into subword units. The token IDs are passed "
  "through the BERT encoder to produce 768-dimensional contextual embeddings for each "
  "token. These embeddings capture the meaning of each word in context — the word 'bank' "
  "in 'river bank' receives a different embedding than 'bank' in 'money bank', enabling "
  "the system to select the correct ISL sign for polysemous words by finding the nearest "
  "gloss embedding in the glossary vector space.")

S("4.3.2 Stage 2 – POS Tagging and Dependency Parsing", sz=12, bold=False)
B("The tokenised sentence is passed to spaCy's en_core_web_sm pipeline for part-of-speech "
  "(POS) tagging and dependency parsing. POS tags identify the grammatical role of each "
  "token (noun, verb, adjective, determiner, etc.), while the dependency parse tree "
  "identifies syntactic relationships — which noun is the subject, which is the object, "
  "and which adjectives modify which nouns. This structural analysis is the foundation "
  "for the reordering step.")

S("4.3.3 Stage 3 – Stop-Word Filtering and Lemmatisation", sz=12, bold=False)
B("Tokens tagged as determiners (the, a, an), auxiliary verbs (is, am, are, was), "
  "copulas (be), and common prepositions (of, in, at) are removed, as ISL does not "
  "encode these grammatical function words through signs. The remaining content words "
  "(nouns, main verbs, adjectives, adverbs, pronouns) are lemmatised using spaCy's "
  "built-in lemmatiser to reduce inflected forms to their base form "
  "(eating→eat, running→run, books→book).")

S("4.3.4 Stage 4 – Gloss Disambiguation", sz=12, bold=False)
B("For words that map to multiple ISL signs depending on context (e.g., 'light' as in "
  "light-weight versus light-brightness), the BERT contextual embedding of the ambiguous "
  "token is compared via cosine similarity against the BERT embeddings of each candidate "
  "gloss's definition in the MongoDB glossary. The gloss with the highest cosine "
  "similarity is selected. Words not found in the glossary after disambiguation are "
  "queued for fingerspelling using the 26-letter ISL alphabet animation library.")

S("4.3.5 Stage 5 – ISL Grammar Reordering", sz=12, bold=False)
B("The filtered, disambiguated gloss list is reordered from English SVO to ISL SOV "
  "structure using the spaCy dependency tree. The algorithm places the subject nominal "
  "phrase first, followed by the object nominal phrase (including its modifying "
  "adjectives in noun-adjective order, as ISL places adjectives after nouns), and "
  "finally the main verb. The complete pipeline is illustrated below with an example:")
BL("Input (English, SVO): 'The boy is eating a red apple.'")
BL("After filtering: boy, eating, red, apple")
BL("After lemmatisation: boy, eat, red, apple")
BL("After role identification: Subject=boy, Object=[apple, red], Verb=eat")
BL("ISL Gloss Output (SOV + noun-adj order): BOY  APPLE  RED  EAT")
BL("Avatar animation sequence: [boy_clip] → [apple_clip] → [red_clip] → [eat_clip]")

S("4.4 Avatar Animation Engine")
B("The 3D avatar is the visual output of the Text-to-Sign pipeline, providing the DHH "
  "user with a natural, animated rendering of the signs corresponding to the hearing "
  "user's message. The avatar engine is built on Three.js r155 and operates entirely "
  "within the user's browser, requiring no server-side rendering.")
B("The humanoid avatar model is a gender-neutral, skin-tone selectable character in "
  "glTF 2.0 binary format (.glb), comprising approximately 15,000 triangles and a "
  "skeleton of 52 bones. The model is loaded once at application startup and cached "
  "in GPU memory. Each ISL sign in the 100-word vocabulary is represented by a "
  "pre-authored animation clip: a JSON array of keyframes, each specifying the "
  "quaternion rotation of every relevant bone (wrist, finger joints) at a given "
  "time offset within the sign's duration.")
B("The Three.js AnimationMixer manages clip playback and cross-fading. When the NLP "
  "module delivers a gloss sequence [G1, G2, G3], the engine: (1) initiates playback "
  "of the G1 clip at full weight; (2) at the 80% point of G1's duration, begins "
  "cross-fading to G2 using Spherical Linear Interpolation (Slerp) over a 0.2-second "
  "blend window; (3) repeats the cross-fade pattern through the sequence; and "
  "(4) cross-fades to a neutral rest-pose clip after the final sign. This pipeline "
  "ensures smooth, natural-looking sign transitions without abrupt positional jumps.")

S("4.5 Feature Engineering")
B("Raw MediaPipe landmark coordinates, while informative, contain redundant information "
  "and are not fully invariant to all recording conditions. SignBridge applies the "
  "following engineered features to improve model robustness. Table 10 summarises "
  "these features and their benefits.")

T(["Feature","Formula / Description","Invariance Achieved"],
  [("Wrist-Relative Coords","L(i) = L(i) − L(wrist)","Translation (hand position in frame)"),
   ("Scale Normalisation","L(i) = L(i) / max(|L|)","Scale (distance from camera)"),
   ("Euclidean Finger Length","d(tip_i, MCP_i)","Captures finger extension degree"),
   ("Inter-fingertip Distance","d(tip_i, tip_j)","Hand openness and finger spread"),
   ("Joint Angle","angle(P_parent, P_joint, P_child)","Camera tilt and rotation"),
   ("Frame Velocity","V(t) = L(t) − L(t−1)","Temporal motion speed and direction"),
   ("Acceleration","A(t) = V(t) − V(t−1)","Temporal motion deceleration patterns"),
  ],
  cap="ML Feature Engineering Summary", num="10")

S("4.6 Training Strategy and Hyperparameters")
B("The CNN–LSTM model was trained using the Adam optimiser with categorical cross-entropy "
  "loss on the 30,000-sample augmented dataset (10,000 original + 20,000 augmented). "
  "An 80/10/10 train/validation/test split was used, stratified by sign class to ensure "
  "equal representation of all 100 signs in each split. Training was performed on a "
  "workstation equipped with an NVIDIA RTX 3060 GPU over approximately 3 hours.")
B("Early stopping with a patience of 15 epochs was applied, monitoring validation loss. "
  "A ReduceLROnPlateau callback halved the learning rate when validation loss stagnated "
  "for 5 consecutive epochs. Model checkpointing saved the weights achieving the lowest "
  "validation loss throughout training. Table 9 lists the final hyperparameter configuration.")

T(["Hyperparameter","Value","Justification"],
  [("Learning Rate (initial)","0.001","Standard Adam default; reduced via scheduler"),
   ("Learning Rate (min)","0.00001","Floor to prevent oscillation near convergence"),
   ("Batch Size","32","Balances GPU memory utilisation and gradient noise"),
   ("Epochs (max)","100","Sufficient; early stopping fired at epoch 78"),
   ("Early Stopping Patience","15","Prevents premature termination on plateaus"),
   ("Dropout Rate (Conv)","0.20","Mild regularisation to retain spatial features"),
   ("Dropout Rate (Dense)","0.30","Stronger regularisation before classification head"),
   ("Optimiser","Adam (β1=0.9, β2=0.999)","Adaptive learning rate for faster convergence"),
   ("Loss Function","Categorical Cross-Entropy","Standard multi-class classification loss"),
   ("Train/Val/Test Split","80% / 10% / 10%","Stratified by sign class label"),
   ("Data Augmentation","Temporal jitter ±2f, noise σ=0.01, speed ±15%","3× effective dataset size"),
  ],
  cap="Hyperparameter Configuration", num="9")

S("4.7 Model Evaluation Metrics")
B("The following evaluation metrics were computed on the held-out 10% test set (3,000 samples):")
BL("Accuracy: The proportion of test samples correctly classified. Primary metric for "
   "comparing model variants during hyperparameter search.")
BL("Precision (macro-averaged): The average across all 100 classes of the ratio of "
   "true positive predictions to all positive predictions for that class. Measures "
   "the rate at which the model avoids false-positive sign predictions.")
BL("Recall (macro-averaged): The average across all 100 classes of the ratio of true "
   "positive predictions to all actual instances of that class. Measures the rate at "
   "which the model correctly identifies each sign.")
BL("F1-Score (macro-averaged): The harmonic mean of precision and recall, providing "
   "a single balanced metric. Used as the primary model selection criterion.")
BL("Confusion Matrix: A 100×100 matrix visualising which sign classes are most commonly "
   "confused with one another, used to guide targeted data augmentation strategies.")
BL("Per-class Precision and Recall: Computed for all 100 sign classes to identify "
   "underperforming signs requiring additional training data.")
BL("Inference Latency: End-to-end time from frame capture to prediction display, "
   "measured on the target hardware (Intel Core i7 laptop CPU) as the mean over "
   "1,000 consecutive prediction cycles.")

PB()
doc.save(r"d:\sign_tone_new\SignBridge_Report_V2.docx")
print("Part 5 saved – Chapter IV complete.")
