#!/usr/bin/env python3
"""
Generate the consolidated Spring 2027 Research Projects & 4-Pod Roadmap document
(both Word .docx and print-ready .pdf) for the public website, plus a copy in
the OneDrive research proposals folder.

Strict privacy rule: No student/member roster assignments or stipend figures.
Deprecated projects (C1, C2, C4, C8-C16) are excluded; original IDs (B5, C5, C7,
B1, B2, C6, B4, B3, A1, C3b, C17) are preserved.
"""

from __future__ import annotations

import html
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from urllib.parse import quote

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT / "assets" / "proposals"
PDF_OUT = OUT_DIR / "Spring_2027_Research_Projects_and_Pods.pdf"
ONEDRIVE_OUT = Path(
    r"C:\Users\zpa18\OneDrive - Simon Fraser University (1sfu)\physically based facial model"
    r"\Eugene-lab-summer26\research proposals and deliverables"
    r"\Spring 2027 Research Projects and Pods (Consolidated).docx"
)

COLOR_PRIMARY = RGBColor(0x0F, 0x17, 0x2A)
COLOR_SECONDARY = RGBColor(0x33, 0x41, 0x55)
COLOR_MUTED = RGBColor(0x64, 0x74, 0x8B)
COLOR_CRIMSON = RGBColor(0xA6, 0x19, 0x2E)
COLOR_BLUE = RGBColor(0x03, 0x69, 0xA1)
COLOR_GREEN = RGBColor(0x04, 0x78, 0x57)

PODS = [
    {
        "pod": "Pod 1",
        "tier": "Tier-1 Priority",
        "color_hex": "A6192E",
        "bg_hex": "FEF2F2",
        "title": "Core Physical Solver, Volumetric Skin & Collisions",
        "codes_short": "B5, C5",
        "summary": (
            "Building our open-source FEBio + Blender soft-tissue solver core with "
            "sag-free initialization, localized lip contact, volumetric skin meshes, "
            "and large-deformation external interactions."
        ),
        "projects": [
            {
                "code": "Project B5",
                "title": "In-House Physical Soft-Tissue Simulator (FEBio + Blender / FEM & XPBD Solver Core)",
                "tag": "Tier-1 Core Solver",
                "description": [
                    (
                        "Engineering an independent, open-source, high-performance soft-tissue and "
                        "biomechanical physical simulator tailored specifically for multi-layered "
                        "facial animation, replacing legacy commercial solvers (such as Ziva VFX) "
                        "with a unified FEBio + Blender / continuum mechanics pipeline."
                    ),
                    (
                        "Core technical milestones include formulating stable numerical solvers "
                        "(non-linear FEM, XPBD/PBD, and Projective Dynamics) incorporating "
                        "hyperelastic constitutive strain energy models, volume preservation, "
                        "passive inertia, two-stage sag-free gravitational initialization, "
                        "localized perioral/lip separation and contact attachments, and "
                        "multi-layered anatomical tissue coupling from deep actuated muscles "
                        "to epidermal skin."
                    ),
                ],
                "deliverables": [
                    "Open-source FEBio + Blender / C++ or Python soft-tissue simulation pipeline for facial anatomy.",
                    "Sag-free gravitational initialization and clean non-interpenetrating lip contact/separation test suite.",
                    "Quantitative stability, volume preservation, and runtime benchmarks against legacy commercial solvers.",
                ],
                "teaches": (
                    "Students gain deep hands-on mastery of continuum mechanics, numerical PDE solvers "
                    "(FEM / XPBD), hyperelastic tissue modeling, and scientific software engineering "
                    "for physically grounded computer graphics."
                ),
            },
            {
                "code": "Project C5",
                "title": "Volumetric Skin Mesh and Large Deformation Interactions",
                "tag": "Tier-1 Volumetric Skin & Collisions",
                "description": [
                    (
                        "A persistent challenge in physically based facial animation is that skin is "
                        "often treated as a thin boundary surface, which limits extreme mechanical "
                        "interactions. In this project, we upgrade the skin representation to a fully "
                        "volumetric tetrahedral mesh integrated with our core physical solver."
                    ),
                    (
                        "Once volumetric skin mechanics are established, the project enables robust "
                        "large-deformation collision responses—supporting both external contact "
                        "(such as a finger or hand physically pressing into and deforming facial tissue) "
                        "and internal contact between adjacent anatomical soft tissues, paving the way "
                        "for high-fidelity interactive and surgical simulations."
                    ),
                ],
                "deliverables": [
                    "A robust volumetric skin mesh solver engineered to support external hand and finger collisions.",
                    "An integrated collision framework resolving both external contact and internal soft-tissue collision responses.",
                    "A formal technical report detailing the continuum mechanics, volumetric meshing, and collision detection algorithms.",
                ],
                "teaches": (
                    "Students learn to design and implement complex continuum mechanics solvers, "
                    "volumetric mesh generation pipelines, and robust collision detection/response "
                    "algorithms for high-fidelity interactive physical simulations."
                ),
            },
        ],
    },
    {
        "pod": "Pod 2",
        "tier": "Tier-2 Priority",
        "color_hex": "0369A1",
        "bg_hex": "F0F9FF",
        "title": "Real-Time Piano-Style Interface, Neural Acceleration & 3D Asset Generation",
        "codes_short": "C7, B3",
        "summary": (
            "Developing deep learning surrogate models and physics-informed neural proxies "
            "to drive our polyphonic piano-style facial authoring interface at 30–60 FPS, "
            "alongside automated personalized 3D facial asset generation (TrueDepth/MediaPipe & MRI)."
        ),
        "projects": [
            {
                "code": "Project C7",
                "title": "Learning-Based Acceleration for Piano-Style Interface",
                "tag": "Tier-2 Neural Physics & Real-Time UI",
                "description": [
                    (
                        "Our lab has developed an interactive 'piano-style' performance interface "
                        "allowing users to 'play' the biomechanical facial model via keyboard chords "
                        "to trigger phonemes, Action Units, and composable co-expressions; however, "
                        "evaluating the underlying non-linear finite-element physics in real time "
                        "remains computationally expensive."
                    ),
                    (
                        "Project C7 addresses this bottleneck by curating our library of physically "
                        "simulated facial trajectories and training a deep learning surrogate model / "
                        "physics-informed neural network (PINN) proxy that learns the non-linear "
                        "mappings from keyboard/muscle inputs to full 3D tissue deformations—achieving "
                        "30–60 FPS real-time interactive responsiveness while preserving volume "
                        "conservation and anatomical fidelity."
                    ),
                ],
                "deliverables": [
                    "A robust data curation and preprocessing pipeline over simulated facial trajectory libraries.",
                    "A trained neural network proxy capable of driving piano-style facial inputs at 30–60 FPS.",
                    "A formal benchmark report comparing inference speed, physical accuracy, and SOTA facial-physics baselines against the full finite-element solver.",
                ],
                "teaches": (
                    "Students operate at the intersection of scientific machine learning (SciML), "
                    "neural physics surrogates, and interactive graphics—learning to accelerate "
                    "complex physical simulation pipelines without sacrificing scientific accuracy."
                ),
            },
            {
                "code": "Project B3",
                "title": "Automated 3D Asset Generation for Physically Based Facial Animation",
                "tag": "Tier-2 Asset Pipeline",
                "description": [
                    (
                        "Generating personalized, physically accurate 3D face assets traditionally "
                        "requires tedious manual setup and topological adjustment. Project B3 automates "
                        "personalized facial asset initialization through two complementary pathways: "
                        "(1) a lightweight smartphone capture pipeline using Apple TrueDepth and MediaPipe "
                        "landmarks to infer personalized skull dimensions, muscle anchors, and skin "
                        "boundaries; and (2) automated boundary generation directly from cross-individual "
                        "volumetric scans such as MRI."
                    ),
                ],
                "deliverables": [
                    "An automated initialization script/app ingesting smartphone TrueDepth video or volumetric scans to output simulation-ready muscle anchors and skin boundaries.",
                    "A comparative accuracy, computational cost, and accessibility analysis across RGB/TrueDepth vs. volumetric MRI initialization.",
                    "A technical report documenting registration success rates and scalability for personalized avatars.",
                ],
                "teaches": (
                    "Students master core concepts in computer vision, monocular/depth geometry "
                    "processing, and automated 3D pipeline design translating raw sensor captures "
                    "into simulation-ready anatomical assets."
                ),
            },
        ],
    },
    {
        "pod": "Pod 3",
        "tier": "Tier-3 Priority",
        "color_hex": "047857",
        "bg_hex": "ECFDF5",
        "title": "Biological Validation & Physics Discriminator",
        "codes_short": "B1, C6",
        "summary": (
            "Validating biomechanical trajectories against sEMG/MRI biological ground truth "
            "and SOTA baselines, and building an anatomical Physics Discriminator "
            "(actively welcoming contributors for C6)."
        ),
        "projects": [
            {
                "code": "Project B1",
                "title": "Validating Physically Based Facial Animation via Biological Ground Truth (MRI & sEMG)",
                "tag": "Tier-3 Biological Validation & Benchmarks",
                "description": [
                    (
                        "A persistent challenge in physically based facial animation is proving that "
                        "simulated muscle trajectories accurately reflect true human biology rather "
                        "than merely producing visually plausible surface deformations. This project "
                        "quantitatively evaluates our biomechanical facial framework against biological "
                        "ground truth—including dynamic magnetic resonance imaging (MRI) and surface "
                        "electromyography (sEMG) datasets—alongside rigorous head-to-head SOTA benchmarks."
                    ),
                    (
                        "Where open-access physiological datasets are incomplete or noisy, the project "
                        "defines structured in-vivo validation protocols (in collaboration with advanced "
                        "imaging facilities) to measure muscle activation timing, firing patterns, and "
                        "volumetric soft-tissue motion."
                    ),
                ],
                "deliverables": [
                    "A Python-based automated error-metric pipeline comparing simulated biomechanical trajectories against recorded sEMG/MRI physiological data and SOTA models.",
                    "Publication-ready quantitative alignment studies mapping structural integrity, landmark kinematics, and energy dynamics against human ground truth.",
                    "A formal academic validation report and reproducible in-vivo data collection protocol.",
                ],
                "teaches": (
                    "Students learn to design rigorous empirical benchmarks for computational models, "
                    "align heterogeneous biological and simulation data, and adapt methodology cleanly "
                    "when confronting real-world experimental dataset constraints."
                ),
            },
            {
                "code": "Project C6",
                "title": 'The "Physics Discriminator" and Anatomical Limits',
                "tag": "Tier-3 Priority • Open for Selective Recruitment",
                "description": [
                    (
                        "A persistent challenge in 3D character animation is that artists frequently "
                        "author expressions that are mathematically possible in software but biologically "
                        "impossible for a real human face (for example, fully raising one eyebrow while "
                        "simultaneously depressing the other beyond anatomical limits). Project C6 develops "
                        "a 'Physics Discriminator' evaluation and correction tool to formalize the "
                        "physiological envelope of human facial motion."
                    ),
                    (
                        "The pipeline evaluates the anatomical plausibility and mesh watertightness of "
                        "artist-authored target poses, identifies physically infeasible deformations, "
                        "and projects extreme inputs onto the nearest physically valid motion trajectory "
                        "without interrupting creative workflow. We welcome motivated applicants interested "
                        "in contributing to Project C6 in Spring 2027."
                    ),
                ],
                "deliverables": [
                    'A "Physics Discriminator" tool/plugin that automatically checks anatomical plausibility and mesh watertightness for facial poses.',
                    "A computational correction pipeline that maps extreme artistic targets onto physically valid motion trajectories.",
                    "A formal technical report defining computable physiological boundary metrics for biomechanical facial animation.",
                ],
                "teaches": (
                    "Students learn to quantify biological limits into computable geometric and "
                    "mechanical metrics, build artist-facing analysis plugins, and bridge strict "
                    "physiological constraints with creative 3D authoring workflows."
                ),
            },
        ],
    },
    {
        "pod": "Pod 4",
        "tier": "Tier-4 Priority",
        "color_hex": "6D28D9",
        "bg_hex": "F5F3FF",
        "title": "Interactive Web Simulator v2, Registration & Specialized Tracks",
        "codes_short": "B4 (v1→v2), A1, B2, C3b, C17",
        "summary": (
            "Advancing our interactive web simulator into v2 (competing with and comparing against "
            "MyoFLAME), packaging automated skin-to-muscle registration (A1), synthesizing "
            "fine-grained micro-expressions and Indigenous phonemes (B2), studying demographic anatomical "
            "variation, and expanding clinical dental biomechanics (actively welcoming contributors for C17)."
        ),
        "projects": [
            {
                "code": "Project B4",
                "title": "Interactive Web Physical Simulator (v1 IdeaVibes Wrap-Up → v2 MyoFLAME Web Comparison)",
                "tag": "Tier-4 WebGL & SOTA Comparison",
                "description": [
                    (
                        "Project B4 brings our physically based facial simulation directly to the browser "
                        "as an accessible, real-time interactive WebGL / Three.js showcase. Phase v1 "
                        "(wrapping up for the January 20, 2027 IdeaVibes competition milestone) migrates "
                        "our kinematic prototype toward an independent GitHub-hosted web soft-tissue "
                        "simulator with interactive gravity, stiffness, and damping controls."
                    ),
                    (
                        "In Spring 2027, Project B4 v2 launches the next major milestone: converting "
                        "our physically based biomechanical facial model into a polished interactive web "
                        "version designed to compete directly with MyoFLAME (SIGGRAPH Asia 2026), "
                        "alongside reimplementing/adapting MyoFLAME's approach for a transparent "
                        "side-by-side web comparison."
                    ),
                ],
                "deliverables": [
                    "B4 v1: Completed independent GitHub-hosted web soft-tissue prototype (Jan 20, 2027).",
                    "B4 v2: Interactive browser deployment of our biomechanical facial model with side-by-side MyoFLAME comparison.",
                    "Performance and visual fidelity analysis comparing interactive web physical simulation against data-driven baselines.",
                ],
                "teaches": (
                    "Students gain hands-on experience in real-time web graphics (WebGL, Three.js, "
                    "Web Workers), LLM-assisted physics solver engineering, and building reproducible "
                    "interactive SOTA comparisons."
                ),
            },
            {
                "code": "Project A1",
                "title": "Automated Pipeline for Skin-to-Muscle Registration for the Whole Head",
                "tag": "Tier-4 Geometry Processing • CAN-CWiC West 2026 Accepted Poster",
                "description": [
                    (
                        "Wrapping and registering an epidermal skin mesh cleanly over customized "
                        "internal musculature for the entire head normally requires hours of manual "
                        "artist cleanup. Project A1 automates this geometry-processing bottleneck "
                        "using Non-Rigid Iterative Closest Point (ICP), automated artifact detection, "
                        "and constrained Laplacian surface fairing to align outer skin cleanly over "
                        "inner musculature without forbidden face intersections."
                    ),
                ],
                "deliverables": [
                    "A standalone Python/C++ tool registering a generic skin mesh onto target whole-head musculature with automated artifact detection and fairing.",
                    "Quantitative roughness, intersection-free safety, and speedup comparisons against manual registration.",
                    "Publication packaging extending our accepted CAN-CWiC West 2026 poster into a full short paper / technical brief.",
                ],
                "teaches": (
                    "Students learn to diagnose geometric pipeline bottlenecks, implement non-rigid "
                    "registration and mesh fairing algorithms from literature, and package research "
                    "software for academic publication."
                ),
            },
            {
                "code": "Project B2",
                "title": "Synthesizing Fine-Grained Facial Dynamics: Micro-Expressions and Indigenous Phonemes",
                "tag": "Tier-4 Fine-Grained Dynamics",
                "description": [
                    (
                        "While conventional facial animation models are optimized for standard English "
                        "phonemes and exaggerated macro-expressions, they often struggle with subtle, "
                        "high-precision facial dynamics. Project B2 targets two challenging articulation "
                        "categories: (1) unique phonetic inventories of Canadian Indigenous languages "
                        "(such as Coast Salish / Hul'q'umi'num'), which require distinctive lip-rounding "
                        "and facial tension for ejective sounds; and (2) involuntary micro-expressions "
                        "(such as repressed smiles and fleeting brow furrows) modeled via asymmetric, "
                        "high-frequency, low-duration muscle bursts."
                    ),
                    (
                        "The objective is to isolate the specific motor unit activations required for "
                        "these fine-grained movements and evaluate whether our physical parameters "
                        "accurately capture subtle skin, lip, and jaw dynamics without losing volume."
                    ),
                ],
                "deliverables": [
                    "A documented asset library of muscle activation parameters for fine-grained micro-expressions and Indigenous phonemes.",
                    "Visual and numerical comparative analyses measuring temporal strain distribution and jaw/lip kinematics against real human video references.",
                    "An academic report evaluating native physical fidelity and novel co-activation strategies.",
                ],
                "teaches": (
                    "Students operate as rigorous experimentalists at the intersection of computer "
                    "graphics, linguistics, and affective computing—designing controlled experiments "
                    "and validating physical outputs against real-world reference data."
                ),
            },
            {
                "code": "Project C3b",
                "title": "Population-Aware Anatomy: Demographic & Morphological Variations in Facial Models",
                "tag": "Tier-4 Bounded Independent Study",
                "description": [
                    (
                        "Standard biomechanical facial models often assume a single generic, healthy "
                        "anatomical topology, overlooking demographic and morphological diversity. "
                        "Scoped cleanly from our morphological variation track, Project C3b investigates "
                        "demographic bias and structural variations (such as anatomical proportions, "
                        "subcutaneous fat layers, and tissue stiffness/aging parameters) in patient-specific "
                        "facial models, analyzing how morphological differences influence dynamic mechanical "
                        "behavior."
                    ),
                ],
                "deliverables": [
                    "A parameterized anatomical variation study characterizing demographic and morphological differences in facial soft-tissue models.",
                    "Quantitative sensitivity analysis evaluating how material and structural variations alter simulated facial deformations.",
                    "A self-contained technical report documenting bias findings and anatomical parameterization guidelines.",
                ],
                "teaches": (
                    "Students learn to formulate rigorous anatomical parameterizations, analyze "
                    "demographic generalizability in computational models, and run structured "
                    "mechanical sensitivity studies."
                ),
            },
            {
                "code": "Project C17",
                "title": "Tooth & Orthodontic Aligner Digital Twin Simulation",
                "tag": "Tier-4 Clinical Collaboration • Open for Selective Recruitment",
                "description": [
                    (
                        "A cross-institutional clinical biomechanics collaboration with researchers at "
                        "the University of British Columbia (UBC), inspired by recent SIGGRAPH Asia 2026 "
                        "work on dental biomechanics. Project C17 develops a finite-element digital twin "
                        "simulating mechanical contact, force transmission, and displacement between "
                        "human teeth and clear orthodontic aligners to support dental treatment planning "
                        "and clinical visualization."
                    ),
                    (
                        "We welcome motivated students with strong FEM, contact mechanics, or geometry "
                        "processing backgrounds interested in contributing to Project C17 in Spring 2027."
                    ),
                ],
                "deliverables": [
                    "A finite-element contact simulation pipeline modeling tooth-to-aligner mechanical interactions.",
                    "Validation benchmarks quantifying orthodontic force distribution and predicted tooth displacement.",
                    "Collaborative clinical research report targeting graphics/biomedical venues (e.g., SIGGRAPH Poster, MICCAI, or Dental Biomechanics).",
                ],
                "teaches": (
                    "Students gain interdisciplinary experience applying finite-element contact "
                    "mechanics and geometric modeling directly to real-world dental and biomedical "
                    "digital twin challenges."
                ),
            },
        ],
    },
]


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def add_run(p, text: str, size: float = 10.0, bold: bool = False, italic: bool = False, color: RGBColor = COLOR_PRIMARY):
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    r.font.color.rgb = color
    return r


def add_bottom_border(p, color_hex: str = "A6192E", sz: str = "12"):
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color_hex}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)


def build_docx():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # Header banner
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    add_run(p_title, "Spring 2027 Research Projects & 4-Pod Roadmap", size=20, bold=True, color=COLOR_CRIMSON)

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(6)
    add_run(
        p_sub,
        "Facial Animation & Biomechanics Research Group  |  GrUVi ({graphics} ∪ {vision}) Laboratory, Simon Fraser University",
        size=10.5,
        bold=True,
        color=COLOR_SECONDARY,
    )

    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(0)
    p_meta.paragraph_format.space_after = Pt(12)
    add_run(
        p_meta,
        "Research Lead & Mentor: Zhiyun (Richard) Peng (zpa18@sfu.ca)  •  Faculty Advisor: Dr. Eugene Fiume  •  Updated: December 2026",
        size=9.5,
        color=COLOR_MUTED,
    )
    add_bottom_border(p_meta, "A6192E", "10")

    # Intro paragraph
    p_intro = doc.add_paragraph()
    p_intro.paragraph_format.space_before = Pt(4)
    p_intro.paragraph_format.space_after = Pt(10)
    p_intro.paragraph_format.line_spacing = 1.15
    add_run(
        p_intro,
        (
            "This consolidated document organizes our active Spring 2027 research projects into "
            "4 Research Pods ranked by priority tier (Tier-1 through Tier-4), retaining original "
            "project identifiers (B5, C5, C7, B3, B1, C6, B4, A1, B2, C3b, C17) for continuity "
            "across papers, codebases, and milestones while removing deprecated or paused tracks. "
            "Each pod features focused mentorship and a clear pathway toward 2027 publications. "
            "We also welcome targeted applications from motivated students and collaborators—especially "
            "for Project C6 (Physics Discriminator) and Project C17 (Tooth & Aligner Digital Twin), "
            "as well as strong contributors aligned with our core pods."
        ),
        size=10,
        color=COLOR_SECONDARY,
    )

    # Summary Table
    p_sum_h = doc.add_paragraph()
    p_sum_h.paragraph_format.space_before = Pt(4)
    p_sum_h.paragraph_format.space_after = Pt(6)
    add_run(p_sum_h, "Spring 2027 4-Pod Priority Overview", size=13, bold=True, color=COLOR_PRIMARY)

    tbl = doc.add_table(rows=1 + len(PODS), cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    widths = [Inches(1.15), Inches(1.55), Inches(1.35), Inches(2.85)]

    headers = ["Research Pod", "Priority & Theme", "Active Project IDs", "Spring 2027 Core Focus"]
    for i, text in enumerate(headers):
        cell = tbl.rows[0].cells[i]
        cell.width = widths[i]
        set_cell_shading(cell, "0F172A")
        set_cell_margins(cell, 90, 90, 100, 100)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        add_run(p, text, size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))

    for row_idx, pod in enumerate(PODS, start=1):
        vals = [
            f"{pod['pod']}\n({pod['tier']})",
            pod["title"],
            pod["codes_short"],
            pod["summary"],
        ]
        bg = "F8FAFC" if row_idx % 2 == 1 else "FFFFFF"
        for i, val in enumerate(vals):
            cell = tbl.rows[row_idx].cells[i]
            cell.width = widths[i]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, 80, 80, 100, 100)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.12
            add_run(p, val, size=9.0, bold=(i in (0, 2)), color=COLOR_PRIMARY if i != 3 else COLOR_SECONDARY)

    # Detailed Pod Sections
    for pod in PODS:
        p_pod = doc.add_paragraph()
        p_pod.paragraph_format.space_before = Pt(16)
        p_pod.paragraph_format.space_after = Pt(4)
        p_pod.paragraph_format.keep_with_next = True
        add_run(
            p_pod,
            f"{pod['pod']} ({pod['tier']}) — {pod['title']}  [{pod['codes_short']}]",
            size=14,
            bold=True,
            color=RGBColor.from_string(pod["color_hex"]),
        )
        add_bottom_border(p_pod, pod["color_hex"], "8")

        p_ps = doc.add_paragraph()
        p_ps.paragraph_format.space_before = Pt(2)
        p_ps.paragraph_format.space_after = Pt(8)
        add_run(p_ps, pod["summary"], size=9.5, italic=True, color=COLOR_MUTED)

        for proj in pod["projects"]:
            p_pr = doc.add_paragraph()
            p_pr.paragraph_format.space_before = Pt(8)
            p_pr.paragraph_format.space_after = Pt(3)
            p_pr.paragraph_format.keep_with_next = True
            add_run(p_pr, f"{proj['code']}: ", size=11.5, bold=True, color=RGBColor.from_string(pod["color_hex"]))
            add_run(p_pr, proj["title"], size=11.5, bold=True, color=COLOR_PRIMARY)
            add_run(p_pr, f"  [{proj['tag']}]", size=9.0, bold=True, color=COLOR_MUTED)

            for desc_para in proj["description"]:
                pd = doc.add_paragraph()
                pd.paragraph_format.space_before = Pt(1)
                pd.paragraph_format.space_after = Pt(4)
                pd.paragraph_format.line_spacing = 1.14
                add_run(pd, desc_para, size=9.8, color=COLOR_SECONDARY)

            p_del_h = doc.add_paragraph()
            p_del_h.paragraph_format.space_before = Pt(2)
            p_del_h.paragraph_format.space_after = Pt(2)
            p_del_h.paragraph_format.keep_with_next = True
            add_run(p_del_h, "Key Deliverables:", size=9.5, bold=True, color=COLOR_PRIMARY)

            for d in proj["deliverables"]:
                pb = doc.add_paragraph()
                pb.paragraph_format.space_before = Pt(0.5)
                pb.paragraph_format.space_after = Pt(2)
                pb.paragraph_format.left_indent = Inches(0.28)
                pb.paragraph_format.first_line_indent = Inches(-0.16)
                pb.paragraph_format.line_spacing = 1.12
                add_run(pb, "• ", size=9.5, bold=True, color=RGBColor.from_string(pod["color_hex"]))
                add_run(pb, d, size=9.5, color=COLOR_SECONDARY)

            p_t = doc.add_paragraph()
            p_t.paragraph_format.space_before = Pt(3)
            p_t.paragraph_format.space_after = Pt(8)
            p_t.paragraph_format.left_indent = Inches(0.15)
            p_t.paragraph_format.line_spacing = 1.12
            add_run(p_t, "Why it teaches research: ", size=9.5, bold=True, color=COLOR_PRIMARY)
            add_run(p_t, proj["teaches"], size=9.5, italic=True, color=COLOR_SECONDARY)

    # How to Apply / Get Involved
    p_app = doc.add_paragraph()
    p_app.paragraph_format.space_before = Pt(14)
    p_app.paragraph_format.space_after = Pt(4)
    add_run(p_app, "How to Get Involved (Spring 2027)", size=13, bold=True, color=COLOR_CRIMSON)
    add_bottom_border(p_app, "A6192E", "8")

    p_app_body = doc.add_paragraph()
    p_app_body.paragraph_format.space_before = Pt(4)
    p_app_body.paragraph_format.space_after = Pt(4)
    p_app_body.paragraph_format.line_spacing = 1.15
    add_run(
        p_app_body,
        (
            "Motivated SFU students, visiting researchers, and external collaborators are welcome to "
            "reach out regarding our Spring 2027 Research Pods. We are particularly open to targeted "
            "new contributors for Project C6 (Physics Discriminator & Anatomical Limits) and Project C17 "
            "(Tooth & Orthodontic Aligner Digital Twin), as well as strong applicants with experience "
            "in FEM/XPBD solvers, neural surrogates, sEMG/MRI validation, or WebGL/Three.js."
        ),
        size=9.8,
        color=COLOR_SECONDARY,
    )

    p_contact = doc.add_paragraph()
    p_contact.paragraph_format.space_before = Pt(2)
    p_contact.paragraph_format.space_after = Pt(0)
    add_run(p_contact, "Contact: ", size=9.8, bold=True, color=COLOR_PRIMARY)
    add_run(
        p_contact,
        "Email Zhiyun (Richard) Peng at zpa18@sfu.ca with your CV/resume, GitHub/portfolio link, "
        "and the Project ID(s) / Pod that interest you most. Website: https://zhiyunrichardpeng.github.io/",
        size=9.8,
        color=COLOR_BLUE,
    )

    if ONEDRIVE_OUT.parent.exists():
        doc.save(ONEDRIVE_OUT)
        print(f"[OK] Wrote private OneDrive Word copy: {ONEDRIVE_OUT} ({ONEDRIVE_OUT.stat().st_size:,} bytes)")
    else:
        print(f"[WARN] OneDrive target directory not found: {ONEDRIVE_OUT.parent}")


def find_browser() -> str | None:
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        shutil.which("msedge"),
        shutil.which("chrome"),
    ]
    for c in candidates:
        if c and Path(c).exists():
            return str(c)
    return None


def build_pdf():
    browser = find_browser()
    if not browser:
        print("[WARN] Edge/Chrome not found; skipping PDF generation.", file=sys.stderr)
        return

    rows_html = []
    for pod in PODS:
        rows_html.append(
            f"""
            <tr>
                <td><strong>{html.escape(pod['pod'])}</strong><br><span class="tier-pill" style="color:#{pod['color_hex']};background:#{pod['bg_hex']};">{html.escape(pod['tier'])}</span></td>
                <td><strong>{html.escape(pod['title'])}</strong></td>
                <td><code>{html.escape(pod['codes_short'])}</code></td>
                <td>{html.escape(pod['summary'])}</td>
            </tr>
            """
        )

    sections_html = []
    for pod in PODS:
        projs_html = []
        for proj in pod["projects"]:
            desc_html = "".join(f"<p>{html.escape(d)}</p>" for d in proj["description"])
            deliv_html = "".join(f"<li>{html.escape(d)}</li>" for d in proj["deliverables"])
            projs_html.append(
                f"""
                <div class="proj-card" style="border-left-color:#{pod['color_hex']};">
                    <div class="proj-header">
                        <span class="proj-code" style="color:#{pod['color_hex']};background:#{pod['bg_hex']};">{html.escape(proj['code'])}</span>
                        <span class="proj-tag">{html.escape(proj['tag'])}</span>
                    </div>
                    <h3>{html.escape(proj['title'])}</h3>
                    {desc_html}
                    <div class="deliv-label">Key Deliverables</div>
                    <ul>{deliv_html}</ul>
                    <div class="teaches"><strong>Why it teaches research:</strong> {html.escape(proj['teaches'])}</div>
                </div>
                """
            )
        sections_html.append(
            f"""
            <section class="pod-section">
                <h2 style="color:#{pod['color_hex']};border-bottom-color:#{pod['color_hex']};">
                    {html.escape(pod['pod'])} ({html.escape(pod['tier'])}) &mdash; {html.escape(pod['title'])}
                    <span class="pod-codes">[{html.escape(pod['codes_short'])}]</span>
                </h2>
                <p class="pod-summary">{html.escape(pod['summary'])}</p>
                {''.join(projs_html)}
            </section>
            """
        )

    doc_html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Spring 2027 Research Projects &amp; 4-Pod Roadmap</title>
<style>
  @page {{ size: letter; margin: 0.6in 0.65in; }}
  body {{ font-family: "Segoe UI", Calibri, Arial, sans-serif; color: #0f172a; font-size: 9.6pt; line-height: 1.45; margin: 0; }}
  .doc-header {{ border-bottom: 2px solid #a6192e; padding-bottom: 8px; margin-bottom: 12px; }}
  h1 {{ margin: 0 0 4px; font-size: 18pt; color: #a6192e; }}
  .subtitle {{ font-size: 10pt; font-weight: 600; color: #334155; margin-bottom: 3px; }}
  .meta {{ font-size: 8.8pt; color: #64748b; }}
  .intro {{ color: #334155; margin: 0 0 12px; }}
  table {{ width: 100%; border-collapse: collapse; margin-bottom: 16px; font-size: 8.8pt; }}
  th {{ background: #0f172a; color: #fff; text-align: left; padding: 6px 8px; font-weight: 600; }}
  td {{ border: 1px solid #cbd5e1; padding: 6px 8px; vertical-align: top; }}
  tr:nth-child(even) td {{ background: #f8fafc; }}
  .tier-pill {{ display: inline-block; margin-top: 2px; padding: 1px 6px; border-radius: 4px; font-size: 7.8pt; font-weight: 700; }}
  code {{ font-family: Consolas, monospace; font-weight: 700; font-size: 8.6pt; color: #0f172a; }}
  h2 {{ font-size: 12.5pt; margin: 16px 0 4px; padding-bottom: 3px; border-bottom: 1.5px solid #334155; page-break-after: avoid; }}
  .pod-codes {{ font-size: 9.5pt; font-weight: 600; color: #475569; margin-left: 4px; }}
  .pod-summary {{ font-style: italic; color: #475569; margin: 0 0 8px; font-size: 9.2pt; }}
  .proj-card {{ border: 1px solid #e2e8f0; border-left: 3.5px solid #a6192e; border-radius: 5px; padding: 8px 11px; margin-bottom: 10px; background: #fff; break-inside: avoid; }}
  .proj-header {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 4px; }}
  .proj-code {{ display: inline-block; padding: 1px 7px; border-radius: 4px; font-size: 8.5pt; font-weight: 700; }}
  .proj-tag {{ font-size: 8pt; font-weight: 600; color: #64748b; }}
  h3 {{ margin: 0 0 5px; font-size: 10.6pt; color: #0f172a; }}
  .proj-card p {{ margin: 0 0 5px; color: #334155; }}
  .deliv-label {{ font-weight: 700; font-size: 9pt; color: #0f172a; margin-top: 4px; }}
  ul {{ margin: 2px 0 6px; padding-left: 18px; color: #334155; }}
  li {{ margin-bottom: 2px; }}
  .teaches {{ font-size: 9pt; color: #475569; background: #f8fafc; padding: 5px 8px; border-radius: 4px; }}
  .apply-box {{ border: 1px solid #cbd5e1; border-left: 4px solid #a6192e; background: #fff7f8; padding: 10px 12px; border-radius: 5px; margin-top: 14px; break-inside: avoid; }}
  .apply-box h2 {{ border: none; margin: 0 0 5px; color: #a6192e; font-size: 11.5pt; padding: 0; }}
</style>
</head>
<body>
  <div class="doc-header">
    <h1>Spring 2027 Research Projects &amp; 4-Pod Roadmap</h1>
    <div class="subtitle">Facial Animation &amp; Biomechanics Research Group &bull; GrUVi ({{graphics}} &cup; {{vision}}) Laboratory, Simon Fraser University</div>
    <div class="meta">Research Lead &amp; Mentor: Zhiyun (Richard) Peng (zpa18@sfu.ca) &bull; Faculty Advisor: Dr. Eugene Fiume &bull; Updated: December 2026</div>
  </div>
  <p class="intro">
    This consolidated document organizes our active Spring 2027 research projects into 4 Research Pods ranked by priority tier (Tier-1 through Tier-4), retaining original project identifiers (B5, C5, C7, B3, B1, C6, B4, A1, B2, C3b, C17) while removing deprecated or paused tracks. We welcome targeted applications from motivated students and collaborators&mdash;especially for <strong>Project C6</strong> and <strong>Project C17</strong>, as well as strong contributors aligned with our core pods.
  </p>
  <table>
    <thead>
      <tr>
        <th style="width:17%;">Research Pod</th>
        <th style="width:24%;">Theme</th>
        <th style="width:18%;">Project IDs</th>
        <th style="width:41%;">Spring 2027 Core Focus</th>
      </tr>
    </thead>
    <tbody>
      {''.join(rows_html)}
    </tbody>
  </table>
  {''.join(sections_html)}
  <div class="apply-box">
    <h2>How to Get Involved (Spring 2027)</h2>
    <p style="margin:0 0 4px;">
      Motivated SFU students, visiting researchers, and external collaborators are welcome to reach out regarding our Spring 2027 Research Pods. We are particularly open to targeted contributors for <strong>Project C6</strong> (Physics Discriminator &amp; Anatomical Limits) and <strong>Project C17</strong> (Tooth &amp; Orthodontic Aligner Digital Twin), as well as strong applicants with experience in FEM/XPBD solvers, neural surrogates, sEMG/MRI validation, or WebGL/Three.js.
    </p>
    <p style="margin:0;"><strong>Contact:</strong> Email Zhiyun (Richard) Peng at <a href="mailto:zpa18@sfu.ca">zpa18@sfu.ca</a> with your CV/resume, GitHub/portfolio link, and preferred Project ID(s) / Pod. Website: https://zhiyunrichardpeng.github.io/</p>
  </div>
</body>
</html>
"""

    with tempfile.TemporaryDirectory(prefix="proposal_pdf_", ignore_cleanup_errors=True) as tmpdir:
        tmp_html = Path(tmpdir) / "proposals.html"
        tmp_pdf = Path(tmpdir) / "proposals.pdf"
        tmp_html.write_text(doc_html, encoding="utf-8")
        file_url = "file:///" + quote(tmp_html.resolve().as_posix(), safe="/:")
        cmd = [
            browser,
            "--headless=new",
            "--disable-gpu",
            "--no-first-run",
            "--disable-extensions",
            f"--user-data-dir={tmpdir}",
            "--no-pdf-header-footer",
            f"--print-to-pdf={tmp_pdf.resolve()}",
            file_url,
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        if res.returncode == 0 and tmp_pdf.exists() and tmp_pdf.stat().st_size > 1000:
            shutil.copy2(tmp_pdf, PDF_OUT)
            print(f"[OK] Wrote {PDF_OUT.relative_to(ROOT)} ({PDF_OUT.stat().st_size:,} bytes)")
        else:
            print(f"[ERR] PDF build failed (rc={res.returncode}): {res.stderr}", file=sys.stderr)


if __name__ == "__main__":
    build_docx()
    build_pdf()
