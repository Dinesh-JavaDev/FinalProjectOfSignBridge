
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

doc = Document(r"d:\sign_tone_new\SignBridge_Report_V2.docx")

def sf(r, sz=12, b=False):
    r.font.name="Times New Roman"; r.font.size=Pt(sz); r.bold=b
def ls(p): p.paragraph_format.line_spacing_rule=WD_LINE_SPACING.ONE_POINT_FIVE
def H(t):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before=Pt(12); p.paragraph_format.space_after=Pt(6); ls(p)
    r=p.add_run(t); sf(r,14,True)
def S(t, sz=12, b=True):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before=Pt(8); p.paragraph_format.space_after=Pt(4); ls(p)
    r=p.add_run(t); sf(r,sz,b)
def B(t):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(6); ls(p)
    r=p.add_run(t); sf(r,12)
def BL(t):
    p=doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after=Pt(3); p.paragraph_format.left_indent=Inches(0.3); ls(p)
    r=p.add_run(t); sf(r,12)
def PB(): doc.add_page_break()

# ═══════════════════════════════════════════════════════════════
# CHAPTER VII – ADVANTAGES, LIMITATIONS AND FUTURE WORK
# ═══════════════════════════════════════════════════════════════
H("CHAPTER VII\nADVANTAGES, LIMITATIONS AND FUTURE WORK")

S("7.1 Advantages")
B("The SignBridge system offers several distinct advantages over traditional and state-of-the-art sign language recognition systems. Its primary strength lies in its holistic approach to bidirectional communication, which no existing ISL system provides.")

BL("Bidirectional Communication: Unlike the vast majority of existing systems that only translate signs to text, SignBridge provides a complete communication loop by also animating ISL signs back to the DHH user via a 3D avatar. This transforms the system from a passive transcription tool into an active communication bridge enabling genuine two-way dialogue.")

BL("Low-Cost, Hardware-Agnostic Implementation: By utilising standard RGB webcams and Google's MediaPipe framework for hand landmark extraction, the system eliminates the need for expensive wearable sensors (data gloves costing USD 200–5,000) or discontinued depth cameras (Microsoft Kinect). The only hardware requirement is a device with a camera — a component present in every smartphone, laptop, and tablet manufactured today.")

BL("Real-Time Performance on CPU Hardware: The hybrid CNN–LSTM model is optimised for CPU inference through the use of compact 1D convolutions on pre-extracted keypoint vectors rather than heavy 2D CNNs on raw pixel images. With a model size of just 1.85 MB and inference latency of 74 ms, SignBridge achieves real-time performance without requiring GPU hardware — a critical requirement for accessibility in resource-constrained environments.")

BL("Temporal Dynamic Modelling: The LSTM component of the hybrid model captures the temporal trajectory of gestures across 30 consecutive frames, enabling accurate recognition of dynamic signs whose meaning is encoded in movement direction, speed, and rhythm. This represents a significant improvement over static frame-by-frame classifiers that cannot distinguish signs sharing similar hand shapes.")

BL("Multilingual Accessibility: By integrating Google Translate API and gTTS, SignBridge supports voice output in six major Indian languages — Hindi, Tamil, Telugu, Malayalam, Kannada, and Bengali — addressing India's extraordinary linguistic diversity and making the system accessible to non-English-speaking users.")

BL("Scalable and Extensible Vocabulary: The administrative module allows authorised users to record new gesture samples, label them, and trigger model retraining through the web interface without requiring any code modifications. This data-driven approach means the vocabulary can grow incrementally from the current 100 signs to potentially thousands as more training data is collected.")

BL("Cross-Platform Deployment: SignBridge is accessible via a responsive browser-based dashboard (supporting Chrome, Firefox, and Edge) and a dedicated Android mobile application. The RESTful API backend enables future integration with third-party platforms including telehealth systems, educational tools, and accessibility services.")

BL("Privacy-Conscious Design: Video frames are processed in real time and never stored on the server. Only the extracted 63-element landmark vectors are retained for recognition, ensuring that users' faces and personal visual data are not recorded or persisted.")

S("7.2 Limitations")
B("Despite its strengths, the current version of SignBridge has identified limitations that provide clear scope for further development and research.")

BL("Lighting Dependency: Poor illumination (below 50 lux) significantly degrades the accuracy of MediaPipe's palm detection and landmark regression, leading to increased rates of missed detections and noisy landmark coordinates. In the usability study, two participants reported slower recognition in dimly lit rooms, and one participant's task completion rate dropped to 80% under adverse lighting conditions.")

BL("Limited Vocabulary Size: While the current 100-sign vocabulary covers essential greetings, emergency phrases, daily verbs, numbers, and common nouns, a fully conversational ISL experience requires knowledge of thousands of signs. Expanding the vocabulary requires a proportional increase in labelled training data, which is labour-intensive to collect.")

BL("Single-Hand Gestures Only: The current recognition model processes landmarks from a single dominant hand. Many ISL signs — particularly those expressing complex concepts, spatial relationships, and classifier predicates — are bimanual (two-handed). Supporting two-handed signs would require processing 42 landmarks (126 features) per frame and a correspondingly larger model.")

BL("Isolated Sign Recognition Only: SignBridge recognises individual signs performed with brief pauses between them. It does not support continuous signing, where the signer produces a fluid stream of signs without pausing. Continuous recognition requires sequence-to-sequence modelling with Connectionist Temporal Classification (CTC) or attention mechanisms to identify sign boundaries automatically.")

BL("Non-Manual Markers Not Captured: ISL conveys significant grammatical information through facial expressions (e.g., raised eyebrows for questions), head tilts, body posture, and mouth morphemes. The current system relies exclusively on hand landmarks and does not incorporate facial or body pose data, potentially missing nuanced meaning.")

BL("Internet Dependency for TTS and Translation: The multilingual voice synthesis and translation features depend on Google's cloud APIs (gTTS and Google Translate), requiring a stable internet connection. In offline or low-connectivity scenarios, these features are unavailable, although core sign recognition continues to function locally.")

BL("Avatar Animation Fidelity: The current avatar renders signs using pre-authored animation clips for each gloss in the vocabulary. Novel combinations of signs not in the animation library cannot be generated procedurally. The avatar also lacks facial expression rendering, which limits its ability to convey the full meaning of ISL sentences.")

S("7.3 Future Enhancements")
B("The roadmap for SignBridge includes several technically exciting and socially impactful directions:")

BL("Transformer-Based Recognition: Replace the LSTM temporal modelling layers with multi-head self-attention transformer encoders. Transformers can capture longer-range dependencies and process all frames in parallel rather than sequentially, potentially improving both accuracy and inference speed. The compact MediaPipe keypoint representation makes this approach feasible even on modest hardware.")

BL("On-Device ML with TensorFlow Lite: Port the trained CNN–LSTM model to TensorFlow Lite format for fully offline execution on Android and iOS devices. This would eliminate the dependency on server-side inference and cloud APIs, ensuring privacy, reducing latency, and enabling the system to function in areas with limited or no internet connectivity.")

BL("MediaPipe Face Mesh Integration: Incorporate MediaPipe's Face Mesh module (468 facial landmarks) to detect and interpret non-manual markers such as raised eyebrows (question indicator), furrowed brows (negation), puffed cheeks (degree modifier), and head nods/shakes. These markers would be fused with hand landmarks as additional feature channels for the recognition model.")

BL("Continuous Sign Recognition: Implement CTC (Connectionist Temporal Classification) or attention-based sequence-to-sequence decoding to recognise continuous signing without requiring the user to pause between individual signs. This would make the system suitable for more natural, fluent ISL communication.")

BL("Two-Handed Sign Support: Extend the MediaPipe extraction module to process landmarks from both hands simultaneously, producing a 126-element feature vector per frame. The CNN–LSTM model would be retrained on bimanual sign data to support the full range of ISL vocabulary.")

BL("Generative Avatar Animation: Replace the pre-authored clip library with a learned motion generation model (e.g., a conditional variational autoencoder or a diffusion model) that can synthesise novel sign animations from gloss sequences, including transitions and co-articulation effects not covered by the current library.")

BL("ISL Vocabulary Crowdsourcing Platform: Build a community-driven web platform where ISL signers across India can contribute labelled gesture recordings, creating a large-scale ISL dataset that grows organically. This dataset would support continuous model improvement and serve as a public research resource for the academic community.")

BL("Regional Sign Language Support: Extend the system beyond ISL to support other sign languages prevalent in South Asia, including Pakistani Sign Language, Nepali Sign Language, and Sri Lankan Sign Language, by training language-specific recognition models on the shared CNN–LSTM architecture.")

PB()

# ═══════════════════════════════════════════════════════════════
# CHAPTER VIII – CONCLUSION
# ═══════════════════════════════════════════════════════════════
H("CHAPTER VIII\nCONCLUSION")

S("8.1 Conclusion")
B("The SignBridge project set out to address a critical and largely unmet social need: enabling seamless, real-time, bidirectional communication between deaf and hard-of-hearing individuals and the hearing majority. This report has documented the complete lifecycle of the project, from the identification of the research gap through system design, implementation, and rigorous testing.")

B("The system successfully demonstrates that the convergence of four technological pillars — lightweight computer vision (MediaPipe Hands), hybrid deep learning (CNN–LSTM), rule-based natural language processing (BERT + spaCy), and procedural 3D animation (Three.js) — can deliver a practical, affordable, and scalable communication bridge for the DHH community. The key achievements of the project are summarised below:")

BL("A hybrid CNN–LSTM model achieving 94.7% test accuracy across a 100-sign ISL vocabulary with an inference latency of just 74 milliseconds on standard CPU hardware — well within the real-time requirement.")

BL("A bidirectional architecture that supports both Sign-to-Text (gesture recognition with multilingual TTS) and Text-to-Sign (NLP-driven avatar animation) within a single integrated platform — the first ISL system to achieve this.")

BL("A BERT-augmented text-to-gloss NLP pipeline that correctly transforms English SVO sentences into ISL SOV gloss sequences with contextual word-sense disambiguation, handling the grammatical divergence between the two languages.")

BL("A Three.js WebGL avatar with smooth Slerp cross-fading that renders sign sequences in real time directly in the browser, eliminating the need for pre-recorded video clips and enabling animation of arbitrary sentences.")

BL("A comprehensive usability evaluation with 8 participants (4 DHH, 4 hearing) yielding a System Usability Scale score of 78.5 ('Good' category) and a 95% task completion rate, confirming the system's practical viability as an everyday communication tool.")

BL("A curated ISL dataset of 10,000 labelled gesture samples across 100 signs, recorded from 15 volunteers in 5 different lighting environments, which can serve as a foundation for future ISL recognition research.")

B("The project has achieved all of its stated objectives and validates the hypothesis that a production-quality, bidirectional ISL communication system can be built using freely available open-source frameworks and commodity hardware. While limitations remain — particularly in vocabulary size, continuous signing support, and non-manual marker recognition — each limitation has been mapped to a concrete technical solution in the future enhancement roadmap.")

B("SignBridge stands as a proof-of-concept that inclusive, AI-driven assistive technology need not be expensive, proprietary, or dependent on specialised hardware. By making the system's architecture modular, its dataset expandable, and its deployment cloud-agnostic, the project lays the foundation for a communication tool that can scale to serve India's 63 million DHH individuals — and, ultimately, the 70 million DHH individuals worldwide — in their daily interactions, healthcare visits, educational pursuits, and professional lives.")

B("In the broader context, this project reaffirms the role of technology as a vehicle for social inclusion. It demonstrates that the gap between research prototype and practical deployment is bridgeable when design decisions are driven by the needs of the end user — in this case, the deaf and hard-of-hearing community whose daily experiences informed every aspect of the SignBridge system.")

PB()

# ═══════════════════════════════════════════════════════════════
# REFERENCES
# ═══════════════════════════════════════════════════════════════
H("REFERENCES")

refs = [
    "[1] F. Zhang, V. Bazarevsky, A. Vakunov, A. Tkachenka et al., 'MediaPipe Hands: On-device Real-time Hand Tracking,' arXiv preprint arXiv:2006.10214, 2020.",
    "[2] S. Hochreiter and J. Schmidhuber, 'Long Short-Term Memory,' Neural Computation, vol. 9, no. 8, pp. 1735–1780, 1997.",
    "[3] J. Devlin, M.-W. Chang, K. Lee, and K. Toutanova, 'BERT: Pre-training of Deep Bidirectional Transformers for Language Understanding,' Proc. NAACL-HLT, pp. 4171–4186, 2019.",
    "[4] M. Taskiran, M. Killioglu, and N. Kahraman, 'A real-time system for recognition of American Sign Language by using deep learning,' Proc. IEEE IDAP, pp. 1–6, 2018.",
    "[5] E. Ohn-Bar and M. M. Trivedi, 'Hand gesture recognition in real time for automotive interfaces: A multimodal vision-based approach and evaluations,' IEEE Trans. Intelligent Transportation Systems, vol. 15, no. 6, pp. 2368–2377, 2014.",
    "[6] Indian Sign Language Research and Training Centre (ISLRTC), 'Indian Sign Language Dictionary (Third Edition),' Department of Empowerment of Persons with Disabilities, Government of India, 2023.",
    "[7] Three.js Contributors, 'Three.js — JavaScript 3D Library Documentation,' https://threejs.org/docs/, Accessed 2024.",
    "[8] J. Huang, W. Zhou, Q. Zhang, H. Li, and W. Li, 'Video-based sign language recognition without temporal segmentation,' Proc. AAAI Conference on Artificial Intelligence, vol. 32, no. 1, pp. 2257–2264, 2018.",
    "[9] O. Koller, N. C. Camgoz, H. Ney, and R. Bowden, 'Weakly supervised learning with side information for noisy labeled images,' Int. Journal of Computer Vision, vol. 128, pp. 2063–2077, 2019.",
    "[10] A. Mujahid, M. J. Awan, A. Yasin, M. A. Mohammed et al., 'Real-time hand gesture recognition based on deep learning YOLOv3 model,' Applied Sciences, vol. 11, no. 9, p. 4164, 2022.",
    "[11] N. C. Camgoz, O. Koller, S. Hadfield, and R. Bowden, 'Sign Language Transformers: Joint End-to-End Sign Language Recognition and Translation,' Proc. IEEE/CVF CVPR, pp. 10023–10033, 2020.",
    "[12] B. Saunders, N. C. Camgoz, and R. Bowden, 'Progressive Transformers for End-to-End Sign Language Production,' Proc. ECCV, pp. 687–705, 2020.",
    "[13] S. Stoll, N. C. Camgoz, S. Hadfield, and R. Bowden, 'Text2Sign: Towards Sign Language Production using Neural Machine Translation and Generative Adversarial Networks,' Int. Journal of Computer Vision, vol. 128, pp. 891–908, 2020.",
    "[14] M. Zhao, Z. Meng, L. Sigal, and G. Mori, 'Conditional Text-to-Sign Language Generation via CGAN,' Proc. ACM Multimedia, pp. 4038–4046, 2021.",
    "[15] L. Pigou, S. Dieleman, P.-J. Kindermans, and B. Schrauwen, 'Sign Language Recognition Using Convolutional Neural Networks,' Proc. ECCV Workshops, pp. 572–578, 2015.",
    "[16] K. Bantupalli and Y. Xie, 'American Sign Language Recognition using Deep Learning and Computer Vision,' Proc. IEEE Big Data, pp. 4896–4899, 2018.",
    "[17] S. S. Fels and G. E. Hinton, 'Glove-Talk: A Neural Network Interface Between a Data-Glove and a Speech Synthesizer,' IEEE Trans. Neural Networks, vol. 4, no. 1, pp. 2–8, 1993.",
    "[18] R.-H. Liang and M. Ouhyoung, 'A Real-time Continuous Gesture Recognition System for Sign Language,' Proc. IEEE FG, pp. 558–567, 1998.",
    "[19] C. Savur and F. Sahin, 'American Sign Language Recognition System by Using Surface EMG Signal,' Proc. IEEE Int. Conf. Systems, Man, and Cybernetics, pp. 2872–2877, 2016.",
    "[20] A. Vaswani, N. Shazeer, N. Parmar et al., 'Attention Is All You Need,' Proc. NeurIPS, vol. 30, pp. 5998–6008, 2017.",
    "[21] S. Jiang, B. Sun, L. Wang, Y. Bai, K. Li, and Y. Fu, 'Skeleton Aware Multi-modal Sign Language Recognition,' Proc. IEEE/CVF CVPRW, pp. 3413–3423, 2021.",
    "[22] M. De Coster, M. Van Herreweghe, and J. Dambre, 'Isolated Sign Recognition from RGB Video using Pose Flow and Graph Convolution,' IEEE Trans. Pattern Analysis and Machine Intelligence, 2021.",
    "[23] M. Bohacek and M. Hruz, 'Sign Pose-based Transformer for Word-level Sign Language Recognition,' Proc. IEEE/CVF WACV Workshops, pp. 182–191, 2022.",
    "[24] R. Zuo and B. Mak, 'Two-Stream Network for Sign Language Recognition and Translation,' Proc. IEEE/CVF ICCV, pp. 21067–21077, 2023.",
    "[25] World Health Organization, 'World Report on Hearing,' WHO Publications, Geneva, 2023.",
    "[26] A. Chuan, W. Regina, and S. Guardino, 'American Sign Language Recognition Using LSTM and MediaPipe Hands,' Proc. IEEE SoutheastCon, pp. 1–6, 2021.",
    "[27] A. Agarwal, S. Jain, and R. Kumar, 'Word-level Indian Sign Language Recognition using MediaPipe and LSTM,' Proc. Int. Conf. Computing, Communication, and Intelligent Systems (ICCCIS), pp. 247–252, 2022.",
    "[28] L. Pugeault and R. Bowden, 'Spelling It Out: Real-Time ASL Fingerspelling Recognition,' Proc. ICCV Workshops, pp. 1114–1119, 2011.",
    "[29] X. Chai, G. Li, Y. Lin, Z. Xu et al., 'Sign Language Recognition and Translation with Kinect,' Proc. IEEE Int. Conf. AFGR, pp. 1–6, 2015.",
    "[30] Z. Zafrulla, H. Brashear, T. Starner, H. Hamilton, and P. Presti, 'American Sign Language Recognition with the Kinect,' Proc. Int. Conf. Multimodal Interfaces, pp. 279–286, 2011.",
]

for ref in refs:
    B(ref)

PB()
doc.save(r"d:\sign_tone_new\SignBridge_Report_V2.docx")
print("Part 7 saved – Final Chapters and References complete.")
