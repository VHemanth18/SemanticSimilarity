import os
try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.enum.text import PP_ALIGN
    from pptx.dml.color import RGBColor
except ImportError:
    print("Please install python-pptx: pip install python-pptx")
    exit()

def create_presentation(output_file="Agentic_AI_Research_Pipeline.pptx"):
    prs = Presentation()

    # --- Slide 1: Title Slide ---
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    title = slide.shapes.title
    subtitle = slide.shapes.placeholders[1]
    
    title.text = "Semantic Similarity Pipeline v2"
    subtitle.text = "An Agentic AI Research Project\nAutomating Literature Review & Semantic Analysis"

    # --- Helper function for content slides ---
    def add_content_slide(header, points):
        slide_layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(slide_layout)
        title_shape = slide.shapes.title
        title_shape.text = header
        
        body_shape = slide.shapes.placeholders[1]
        tf = body_shape.text_frame
        
        for point in points:
            p = tf.add_paragraph()
            p.text = point
            p.level = 0
            p.font.size = Pt(20)

    # --- Slide 2: Introduction ---
    add_content_slide("Introduction: The Research Gap", [
        "Problem: The volume of academic literature is growing exponentially.",
        "Challenge: Manual review is slow; Keyword search misses semantic context.",
        "Need: An automated system to identify semantic overlaps and provenance.",
        "Solution: An Agentic AI pipeline that reads, searches, thinks, and reports."
    ])

    # --- Slide 3: Agentic Methodology ---
    add_content_slide("Methodology: Agentic AI Architecture", [
        "The pipeline operates as a system of specialized agents:",
        "1. Perception Agent: Ingests raw PDF data and extracts structure.",
        "2. Retrieval Agent: Dynamically scouts arXiv for relevant corpus data.",
        "3. Cognitive Agent: Uses Sentence Transformers for semantic reasoning.",
        "4. Reporting Agent: Synthesizes findings into visual, explainable reports."
    ])

    # --- Slide 4: Perception Agent ---
    add_content_slide("1. Perception Agent (Input Processing)", [
        "Input: Raw PDF Document.",
        "Tooling: PyMuPDF (fitz), NLTK.",
        "Functions:",
        "  - Heuristic extraction of Title and Abstract.",
        "  - Noise filtering (removing headers/footers).",
        "  - Sentence-level tokenization to prepare for granular embedding."
    ])

    # --- Slide 5: Retrieval Agent ---
    add_content_slide("2. Retrieval Agent (Dynamic Corpus)", [
        "Goal: Build a comparative corpus on-the-fly.",
        "Tooling: arXiv API.",
        "Functions:",
        "  - Queries arXiv based on source document title.",
        "  - Fetches metadata and abstracts for top N results.",
        "  - Supports hybrid mode (Local Directory + Cloud Fetch)."
    ])

    # --- Slide 6: Cognitive Agent ---
    add_content_slide("3. Cognitive Agent (Semantic Analysis)", [
        "Goal: Identify deep semantic similarity.",
        "Tooling: Sentence-Transformers, PyTorch, Scikit-Learn.",
        "Functions:",
        "  - Encodes text into high-dimensional vectors (768-d).",
        "  - Model: princeton-nlp/sup-simcse-bert-base-uncased.",
        "  - Computes Cosine Similarity matrix.",
        "  - Filters matches based on configurable threshold (e.g., 0.75)."
    ])

    # --- Slide 7: Reporting Agent ---
    add_content_slide("4. Reporting Agent (Synthesis)", [
        "Goal: Human-readable, explainable output.",
        "Tooling: FPDF2.",
        "Functions:",
        "  - Generates a PDF report.",
        "  - Visual Highlighting: Color-coded mapping of source sentences.",
        "  - Attribution: Links specific claims to external papers.",
        "  - Portable font management (Times New Roman)."
    ])

    # --- Slide 8: Technical Implementation ---
    add_content_slide("Technical Implementation", [
        "Language: Python 3.x",
        "Configuration: YAML-based (config.yaml) for flexibility.",
        "Dependencies:",
        "  - sentence-transformers (Embeddings)",
        "  - pymupdf (PDF Parsing)",
        "  - arxiv (Data Fetching)",
        "  - fpdf2 (PDF Generation)",
        "  - nltk (Tokenization)"
    ])

    # --- Slide 9: Conclusion ---
    add_content_slide("Conclusion & Future Work", [
        "Summary: Successfully automates semantic provenance tracking.",
        "Impact: Reduces literature review time; highlights novelty.",
        "Future Work:",
        "  - Integration with LLMs (GPT-4) for summarization.",
        "  - Expansion to full-text analysis (beyond abstracts).",
        "  - Graph-based visualization of citation networks."
    ])

    prs.save(output_file)
    print(f"Presentation generated: {output_file}")

if __name__ == "__main__":
    create_presentation()