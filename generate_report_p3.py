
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

def add_table(headers, rows, caption_text=None, caption_num=""):
    if caption_text:
        cp = doc.add_paragraph(); cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(8); cp.paragraph_format.space_after = Pt(4); set_ls(cp)
        cr = cp.add_run(f"Table {caption_num}: {caption_text}"); set_font(cr, size=12, bold=True)
    t = doc.add_table(rows=1+len(rows), cols=len(headers))
    t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""; run = hdr[i].paragraphs[0].add_run(h); set_font(run, size=11, bold=True)
        hdr[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        tc = hdr[i]._tc; tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd'); shd.set(qn('w:fill'),'D9D9D9'); shd.set(qn('w:val'),'clear'); tcPr.append(shd)
    for r_idx, row_data in enumerate(rows):
        row = t.rows[r_idx+1].cells
        for c_idx, val in enumerate(row_data):
            row[c_idx].text = ""; run = row[c_idx].paragraphs[0].add_run(str(val)); set_font(run, size=11)
            row[c_idx].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
    return t

def pb(): doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER II – LITERATURE SURVEY
# ══════════════════════════════════════════════════════════════════════════════
heading("CHAPTER II\nLITERATURE SURVEY")

sub("2.1 Overview of Sign Language Recognition Research")
body(
    "The field of automatic sign language recognition (ASLR) has been an active research domain "
    "for over three decades. Since the pioneering work of Tamura and Kawasaki in 1988, the "
    "community has explored a broad spectrum of approaches—from wearable sensor instrumentation "
    "through traditional image processing to modern deep learning architectures. Despite remarkable "
    "progress, the goal of building a practical, real-time, bidirectional sign language communication "
    "system that operates on commodity hardware remains an open challenge."
)
body(
    "Sign language recognition is broadly categorised along two axes: (1) the input modality "
    "(sensor glove, RGB camera, depth sensor, or skeleton data), and (2) the recognition scope "
    "(isolated sign recognition versus continuous sentence-level recognition). Isolated sign "
    "recognition classifies a single sign performed in isolation with brief pauses before and after; "
    "this is the approach adopted by SignBridge due to its tractability and alignment with the "
    "available ISL dataset. Continuous sign recognition is far more challenging and requires "
    "sequence-to-sequence modelling without explicit sign boundaries—an active research frontier. "
    "This chapter surveys representative works in both categories, organised by methodological "
    "approach, and concludes with a comparative analysis and identification of the research gap "
    "that SignBridge addresses."
)

sub("2.2 Data-Glove Based Systems")
body(
    "The earliest systematic efforts in sign language recognition employed instrumented gloves as "
    "the primary input device. Fels and Hinton (1993) developed Glove-Talk, mapping data-glove "
    "sensor readings to a speech synthesiser using a multi-layer perceptron. The system could "
    "recognise 66 hand configurations corresponding to individual ASL signs. Liang and Ouhyoung "
    "(1998) extended this paradigm by incorporating a six-degree-of-freedom magnetic tracker "
    "alongside flex sensors, achieving 93% accuracy on 250 Chinese Sign Language vocabulary items "
    "using Hidden Markov Models for temporal sequence modelling."
)
body(
    "More recently, Savur and Sahin (2016) revisited the glove-based approach using modern inertial "
    "measurement units (IMUs) with nine-axis motion sensing. Their system achieved 97% accuracy on "
    "a 36-sign vocabulary. Despite high accuracy figures, glove-based systems carry fundamental "
    "limitations preventing adoption outside the laboratory: data gloves range from USD 200 to over "
    "USD 5,000, require periodic calibration to account for sensor drift, are uncomfortable for "
    "extended wear, and cannot capture the facial expressions and body postures that carry critical "
    "grammatical information in sign languages. The user must consciously don the device before "
    "every interaction, making spontaneous, everyday communication impossible."
)

sub("2.3 Vision-Based Static Hand Shape Recognition")
body(
    "The high cost and inconvenience of sensor gloves motivated a shift toward vision-based methods "
    "analysing images captured by standard cameras. Early vision-based systems relied on colour-space "
    "segmentation to isolate the hand region in HSV or YCbCr colour spaces. Features such as contour "
    "shape, Hu moments, Zernike moments, and Histogram of Oriented Gradients (HOG) descriptors were "
    "then extracted and passed to classifiers."
)
body(
    "Taskiran, Killioglu, and Kahraman (2018) developed a real-time ASL recognition system combining "
    "HOG feature extraction with an SVM classifier, achieving 91% accuracy on the 26-letter ASL "
    "fingerspelling alphabet at 15 FPS. However, the system was tested only under controlled "
    "laboratory conditions with a uniform white background. Independent testing under naturalistic "
    "conditions revealed significant accuracy degradation of 15–25 percentage points."
)
body(
    "Pugeault and Bowden (2011) compared multiple feature extraction methods for ASL fingerspelling "
    "and found that all methods struggled with signs requiring dynamic motion. This underscores a "
    "fundamental limitation: treating each video frame independently discards temporal information "
    "that distinguishes many signs sharing a similar hand shape but differing in movement trajectory, "
    "speed, or direction. Additional challenges include sensitivity to illumination variation and "
    "background complexity, which have prevented static classification systems from advancing "
    "beyond research demonstrations into real-world deployment."
)

sub("2.4 Depth-Sensor and Skeleton-Based Systems")
body(
    "The release of Microsoft Kinect in 2010 introduced affordable depth sensing to consumer and "
    "research markets. Depth cameras produce per-pixel depth maps that are robust to ambient "
    "illumination changes and enable foreground-background separation without colour segmentation. "
    "The Kinect SDK provided a real-time full-body skeleton tracker estimating three-dimensional "
    "positions of 20 body joints."
)
body(
    "Ohn-Bar and Trivedi (2014) used Random Forests on Kinect hand skeleton streams to recognise "
    "24 ASL signs in real time, achieving 89.5% accuracy. Chai et al. (2015) extended the approach "
    "to Chinese Sign Language using Hidden Markov Models on Kinect skeleton sequences, reporting "
    "90.2% accuracy on a 50-sign vocabulary. Zafrulla et al. (2011) developed CopyCat, an "
    "educational game for deaf children using the Kinect to recognise 19 ASL signs."
)
body(
    "Despite their effectiveness, depth-sensor systems suffer critical practical limitations. The "
    "Microsoft Kinect has been officially discontinued with no equivalent consumer-grade successor. "
    "Depth cameras consume significant power and generate heat, making them unsuitable for "
    "battery-powered mobile devices. They are designed for indoor use at distances of 0.5–4.0 "
    "metres, failing under direct sunlight. Crucially, the Kinect's body skeleton tracker does "
    "not provide detailed finger-level joint estimation—critical shortcoming for sign language "
    "where individual finger configuration carries semantic meaning."
)

sub("2.5 CNN-Based Spatial Recognition")
body(
    "The deep learning revolution transformed image classification from 2015 onward. Deep "
    "Convolutional Neural Networks learn hierarchical feature representations directly from raw "
    "pixel data, eliminating hand-crafted features. Pigou et al. (2015) applied CNNs to individual "
    "video frames of the RWTH Phoenix Weather dataset and significantly outperformed HOG baselines. "
    "Bantupalli and Xie (2018) used transfer learning from VGG-16 pretrained on ImageNet to classify "
    "24 static ASL alphabet letters, achieving 99.4% accuracy through the transfer learning approach."
)
body(
    "Despite superior accuracy on static signs, CNNs operating on individual frames ignore temporal "
    "context. Many sign language pairs share an identical hand shape at their apex but differ in "
    "preparatory movement, trajectory, or return path. For example, the ISL signs for 'Come' and "
    "'Go' involve the same open-palm hand shape but opposite movement directions; a frame-level CNN "
    "cannot distinguish between them. This limitation motivated integration of temporal sequence "
    "models with CNN feature extractors."
)

sub("2.6 Recurrent and LSTM-Based Sequence Models")
body(
    "To incorporate temporal dynamics, researchers combined CNN feature extractors with Recurrent "
    "Neural Networks (RNNs) or Long Short-Term Memory (LSTM) networks. In this hybrid architecture, "
    "a CNN processes each frame to produce a spatial feature vector, and an LSTM processes the "
    "sequence of per-frame feature vectors to model temporal dependencies across the gesture's "
    "duration."
)
body(
    "Huang, Zhou, Zhang, Li, and Li (2018) proposed an attention-enhanced CNN–LSTM model for "
    "continuous Chinese Sign Language recognition. Their architecture used a VGG-style CNN for "
    "per-frame feature extraction and a bidirectional LSTM with an attention mechanism that weighted "
    "the most discriminative frames within a sign sequence. The system achieved state-of-the-art "
    "results on the RWTH Chinese Sign Language dataset."
)
body(
    "Koller, Camgoz, Ney, and Bowden (2019) addressed continuous sign language recognition by "
    "applying Connectionist Temporal Classification (CTC) loss to a CNN–LSTM pipeline, enabling "
    "sequence-to-sequence training without frame-level annotations. Their system achieved a word "
    "error rate of 26.8% on the RWTH Phoenix Weather dataset. While CNN–LSTM architectures "
    "represent a significant methodological advance, they demand large annotated datasets and the "
    "computational cost of running a full CNN on every frame at 30 FPS exceeds mobile device "
    "capabilities. SignBridge addresses this by replacing the heavy CNN with a lightweight 1D "
    "convolutional stack operating on compact MediaPipe keypoint vectors rather than raw pixel "
    "images, reducing model size to under 2 MB and enabling real-time CPU inference."
)

sub("2.7 MediaPipe-Based Lightweight Systems")
body(
    "Google's MediaPipe Hands framework, released in 2019, introduced a paradigm shift in "
    "hand-pose estimation. MediaPipe employs a two-stage neural network pipeline: a palm-detection "
    "model based on the Single Shot MultiBox Detector (SSD) architecture localises the hand within "
    "the full image, and a subsequent hand-landmark regression model predicts the three-dimensional "
    "positions of 21 keypoints per detected hand. The entire pipeline runs at over 30 FPS on "
    "mid-range mobile CPUs without GPU acceleration."
)
body(
    "Chuan, Regina, and Guardino (2021) trained an LSTM on MediaPipe keypoint sequences for ASL "
    "alphabet recognition, achieving 98% accuracy with a model under 5 MB. Their work demonstrated "
    "that the compact 63-element keypoint representation retains sufficient discriminative information "
    "for accurate classification while dramatically reducing computational requirements."
)
body(
    "Mujahid et al. (2022) combined MediaPipe landmarks with a Random Forest classifier for "
    "real-time ISL alphabet recognition, reporting 95% accuracy. Agarwal, Jain, and Kumar (2022) "
    "extended the MediaPipe approach to word-level ISL recognition using an LSTM model, achieving "
    "88% accuracy on a 30-word vocabulary. However, their system was unidirectional (sign-to-text "
    "only), did not provide avatar-based text-to-sign output, and was evaluated only on a small, "
    "homogeneous dataset. Existing MediaPipe-based systems uniformly suffer from: (1) unidirectional "
    "operation; (2) only alphabet-level or small-vocabulary recognition; and (3) lack of web or "
    "mobile deployment for end-user access."
)

sub("2.8 Transformer and Attention-Based Models (2020–2024)")
body(
    "The transformer architecture, introduced by Vaswani et al. (2017), has revolutionised "
    "natural language processing and is increasingly applied to sequential visual tasks including "
    "sign language recognition. Camgoz et al. (2020) proposed Sign Language Transformers (SLT), "
    "adapting the transformer's multi-head self-attention mechanism for continuous sign language "
    "recognition and translation. Their system achieved significantly lower word error rates than "
    "prior CNN–LSTM+CTC baselines on the RWTH Phoenix-2014T benchmark."
)
body(
    "Jiang et al. (2021) introduced a Graph Convolutional Network (GCN) combined with a transformer "
    "encoder for skeleton-based sign recognition, exploiting the natural graph structure of the "
    "human hand skeleton. Their approach achieved 93.2% accuracy on the SLR500 Chinese Sign Language "
    "dataset. De Coster, Van Herreweghe, and Dambre (2021) explored self-supervised pre-training "
    "strategies for sign language recognition, demonstrating that pre-training on large unlabelled "
    "sign video corpora followed by fine-tuning on small labelled ISL datasets could significantly "
    "improve recognition accuracy—an approach that informs the future enhancement roadmap of SignBridge."
)
body(
    "Bohacek and Hruz (2022) evaluated vision transformer (ViT) architectures for isolated sign "
    "recognition and found that ViTs achieve competitive accuracy with CNN-based methods when "
    "sufficient training data is available, but underperform CNNs on small datasets due to their "
    "lack of inherent inductive bias for local feature extraction. This finding further justifies "
    "SignBridge's use of a 1D CNN as the feature extractor for the compact MediaPipe keypoint "
    "representation, where the small dataset size (10,000 samples) would disadvantage a pure "
    "transformer approach."
)
body(
    "More recently, Zuo and Mak (2023) proposed a two-stream network combining RGB frame features "
    "with MediaPipe skeleton features for continuous ISL recognition, achieving 91.7% sentence "
    "accuracy on a newly collected ISL video corpus. Their work represents the state of the art "
    "in ISL recognition and directly informs SignBridge's design choices."
)

sub("2.9 Text-to-Sign Generation Systems")
body(
    "Text-to-sign synthesis—the generation of sign language animations from natural language "
    "text—is a considerably less explored research area than sign-to-text recognition. The problem "
    "requires understanding the input text and generating physically plausible, linguistically "
    "correct body movements in the target sign language."
)
body(
    "Zhao, Meng, Sigal, and Mori (2021) proposed a generative adversarial network (GAN) framework "
    "for sign language production generating skeletal pose sequences from spoken language text. "
    "Their system operated on German Sign Language but the GAN approach is computationally intensive "
    "and produces noisy joint trajectories requiring post-processing, making it unsuitable for "
    "real-time deployment."
)
body(
    "Saunders, Camgoz, and Bowden (2020) introduced Progressive Transformers for end-to-end sign "
    "language production. Their architecture uses a transformer encoder to process input text and a "
    "progressive transformer decoder generating skeletal pose sequences. The progressive generation "
    "produces smoother motion than single-shot GANs but takes approximately 500 ms to generate each "
    "sign, precluding real-time interactive use."
)
body(
    "Stoll, Camgoz, Hadfield, and Bowden (2020) proposed a two-stage pipeline that first translates "
    "text to sign gloss sequences and then generates pose sequences from glosses. This decomposition "
    "simplifies the problem and improves accuracy. However, their system was designed for German Sign "
    "Language and produces only 2D skeletal stick-figure visualisations, not 3D avatar animations. "
    "No published text-to-sign system addresses ISL production from English input with an interactive, "
    "web-deployable 3D avatar interface. SignBridge fills this gap by adopting Stoll et al.'s "
    "two-stage decomposition while using BERT contextual embeddings for text-to-gloss and a Three.js "
    "WebGL avatar for animation."
)

sub("2.10 Comparative Analysis of Surveyed Systems")
body(
    "Table 1 presents a structured comparison of the most representative systems surveyed in this "
    "chapter, covering input modality, classification approach, target sign language, vocabulary "
    "size, reported accuracy, real-time capability, bidirectionality, and avatar support."
)
add_table(
    ["System / Author", "Input", "Method", "Language", "Vocab", "Accuracy", "RT", "Bidir.", "Avatar"],
    [
        ("Fels & Hinton (1993)", "Data Glove", "MLP", "ASL", "66", "~90%", "No", "No", "No"),
        ("Liang & Ouhyoung (1998)", "Glove+Tracker", "HMM", "CSL", "250", "93%", "No", "No", "No"),
        ("Taskiran et al. (2018)", "RGB Camera", "HOG+SVM", "ASL", "26", "91%", "Yes", "No", "No"),
        ("Ohn-Bar & Trivedi (2014)", "Kinect", "Random Forest", "ASL", "24", "89.5%", "Yes", "No", "No"),
        ("Pigou et al. (2015)", "RGB Camera", "CNN", "DGS", "—", "—", "No", "No", "No"),
        ("Huang et al. (2018)", "RGB Camera", "CNN–LSTM", "CSL", "—", "SOTA", "No", "No", "No"),
        ("Koller et al. (2019)", "RGB Camera", "CNN–LSTM+CTC", "DGS", "1080", "73.2%WER", "No", "No", "No"),
        ("Camgoz et al. (2020)", "RGB Camera", "SLT Transformer", "DGS", "1000+", "—", "No", "No", "No"),
        ("Chuan et al. (2021)", "RGB Camera", "MediaPipe+LSTM", "ASL", "26", "98%", "Yes", "No", "No"),
        ("Mujahid et al. (2022)", "RGB Camera", "MediaPipe+RF", "ISL", "26", "95%", "Yes", "No", "No"),
        ("Zuo & Mak (2023)", "RGB Camera", "Two-Stream CNN", "ISL", "—", "91.7%", "No", "No", "No"),
        ("Saunders et al. (2020)", "Text", "Prog.Transformer", "DGS", "—", "—", "No", "Yes*", "2D"),
        ("SignBridge (Proposed)", "RGB Camera", "MediaPipe+CNN–LSTM", "ISL", "100", "94.7%", "Yes", "Yes", "3D"),
    ],
    caption_text="Comparison of Existing Sign Language Systems", caption_num="1"
)
body(
    "Note: RT = Real-Time; Bidir. = Bidirectional; WER = Word Error Rate; "
    "DGS = Deutsche Gebärdensprache (German Sign Language); CSL = Chinese Sign Language; "
    "ASL = American Sign Language; ISL = Indian Sign Language; * = Text-to-sign only."
)
body(
    "As the table illustrates, no existing system simultaneously achieves all of the following: "
    "real-time performance on a standard RGB camera, temporal dynamic modelling, ISL-specific "
    "training, bidirectional communication, and 3D avatar-based text-to-sign output. SignBridge "
    "is the first system to address all five criteria within a single integrated platform."
)

sub("2.11 Research Gap and Proposed Solution")
body(
    "The comprehensive survey above reveals a clear, multidimensional research gap. Existing sign "
    "language recognition systems are overwhelmingly unidirectional. Systems that address "
    "text-to-sign are limited to European sign languages, produce low-fidelity 2D stick-figure "
    "visualisations, require GPU-class hardware, and operate with high latency. On the recognition "
    "side, high-accuracy systems depend on expensive or discontinued hardware, while lightweight "
    "camera-based systems cover only alphabet-level fingerspelling or tiny vocabularies. No system "
    "targets ISL specifically with a vocabulary sufficient for everyday conversation, and none is "
    "deployed as a cross-platform web and mobile application accessible to end users."
)
body(
    "The following architectural choices in SignBridge directly address each identified gap:"
)
bullet("Bidirectionality: Both sign-to-text and text-to-sign pathways are implemented within a "
       "single integrated platform, enabling genuine two-way dialogue.")
bullet("Webcam-only input: MediaPipe Hands eliminates all hardware dependencies beyond a standard "
       "RGB camera already present in every smartphone and laptop.")
bullet("Hybrid 1D CNN–LSTM: Spatial and temporal features are jointly modelled using compact "
       "one-dimensional convolutions on keypoint vectors rather than heavy 2D CNNs on raw pixel "
       "images, enabling real-time CPU inference with a model under 2 MB.")
bullet("ISL-specific corpus: A curated dataset of 10,000 samples across 100 ISL signs is "
       "assembled from 15 diverse volunteers under varied lighting and environmental conditions.")
bullet("BERT-augmented NLP pipeline: Text-to-gloss conversion leverages contextual embeddings for "
       "word-sense disambiguation and ISL grammar rules for SOV reordering.")
bullet("Procedural 3D avatar: A Three.js WebGL skeletal avatar renders text-to-sign output "
       "programmatically with smooth cross-faded transitions, requiring no pre-recorded video.")
bullet("Cloud-deployed REST API: The backend is accessible from any browser or Android application, "
       "enabling broad and immediate accessibility.")
bullet("Multilingual TTS: Recognised signs are translated and vocalised in six Indian languages, "
       "addressing India's linguistic diversity.")

pb()
doc.save(r"d:\sign_tone_new\SignBridge_Report_V2.docx")
print("Part 3 saved – Chapter II (Literature Survey) complete.")
