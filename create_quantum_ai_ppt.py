"""
Script to generate a PowerPoint presentation on Quantum AI
With futuristic visual elements
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import random

# Futuristic color palette
COLORS = {
    'bg_dark': RGBColor(8, 12, 28),       # Deep space blue
    'bg_mid': RGBColor(15, 23, 42),        # Dark blue
    'neon_cyan': RGBColor(0, 255, 255),    # Cyan glow
    'neon_purple': RGBColor(168, 85, 247), # Vibrant purple
    'neon_pink': RGBColor(236, 72, 153),   # Hot pink
    'neon_blue': RGBColor(59, 130, 246),   # Electric blue
    'glow_green': RGBColor(34, 197, 94),   # Matrix green
    'text_light': RGBColor(226, 232, 240), # Light text
    'text_dim': RGBColor(148, 163, 184),   # Dimmed text
    'accent_gold': RGBColor(251, 191, 36), # Gold accent
}

def add_futuristic_elements(slide, prs, style='default'):
    """Add futuristic decorative elements to a slide"""
    
    # Corner accent - top left glowing hexagon
    hex1 = slide.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(-0.3), Inches(-0.3), Inches(1.2), Inches(1.2))
    hex1.fill.solid()
    hex1.fill.fore_color.rgb = COLORS['neon_cyan']
    hex1.line.color.rgb = COLORS['neon_cyan']
    hex1.line.width = Pt(2)
    hex1.fill.fore_color.brightness = 0.4
    
    # Corner accent - bottom right
    hex2 = slide.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(9.2), Inches(6.5), Inches(1.0), Inches(1.0))
    hex2.fill.solid()
    hex2.fill.fore_color.rgb = COLORS['neon_purple']
    hex2.line.color.rgb = COLORS['neon_purple']
    hex2.line.width = Pt(2)
    hex2.fill.fore_color.brightness = 0.4
    
    # Floating orbs/circles for depth
    orb_positions = [(8.5, 0.5, 0.4), (0.3, 6.8, 0.35), (9.3, 3.5, 0.25)]
    orb_colors = [COLORS['neon_pink'], COLORS['neon_blue'], COLORS['glow_green']]
    
    for (x, y, size), color in zip(orb_positions, orb_colors):
        orb = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(size), Inches(size))
        orb.fill.solid()
        orb.fill.fore_color.rgb = color
        orb.fill.fore_color.brightness = 0.3
        orb.line.fill.background()
    
    # Circuit-like horizontal lines
    line1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(7.35), Inches(3), Inches(0.02))
    line1.fill.solid()
    line1.fill.fore_color.rgb = COLORS['neon_cyan']
    line1.fill.fore_color.brightness = 0.2
    line1.line.fill.background()
    
    line2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(7), Inches(7.35), Inches(3), Inches(0.02))
    line2.fill.solid()
    line2.fill.fore_color.rgb = COLORS['neon_purple']
    line2.fill.fore_color.brightness = 0.2
    line2.line.fill.background()
    
    # Small dots for circuit nodes
    dot_positions = [(3, 7.33), (7, 7.33), (1.5, 7.33), (8.5, 7.33)]
    for x, y in dot_positions:
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(0.06), Inches(0.06))
        dot.fill.solid()
        dot.fill.fore_color.rgb = COLORS['neon_cyan']
        dot.line.fill.background()

def add_grid_overlay(slide, prs):
    """Add subtle futuristic grid pattern"""
    # Vertical subtle lines
    for i in range(11):
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(i), Inches(0), Inches(0.005), prs.slide_height)
        line.fill.solid()
        line.fill.fore_color.rgb = RGBColor(30, 41, 59)
        line.line.fill.background()
    
    # Horizontal subtle lines
    for i in range(8):
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(i), prs.slide_width, Inches(0.005))
        line.fill.solid()
        line.fill.fore_color.rgb = RGBColor(30, 41, 59)
        line.line.fill.background()

def add_quantum_particles(slide):
    """Add floating quantum particle effects"""
    particle_data = [
        (1.2, 1.5, 0.08), (8.2, 2.3, 0.06), (7.5, 5.8, 0.07),
        (2.1, 6.2, 0.05), (6.8, 1.2, 0.09), (0.8, 4.5, 0.06),
        (9.0, 5.0, 0.07), (3.5, 0.8, 0.05), (5.2, 6.5, 0.08)
    ]
    colors = [COLORS['neon_cyan'], COLORS['neon_purple'], COLORS['neon_pink'], COLORS['glow_green']]
    
    for i, (x, y, size) in enumerate(particle_data):
        particle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(size), Inches(size))
        particle.fill.solid()
        particle.fill.fore_color.rgb = colors[i % len(colors)]
        particle.line.fill.background()

def add_title_slide(prs, title, subtitle):
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add dark background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLORS['bg_dark']
    shape.line.fill.background()
    
    # Add grid overlay
    add_grid_overlay(slide, prs)
    
    # Large decorative hexagon behind title
    big_hex = slide.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(3), Inches(1.5), Inches(4), Inches(4))
    big_hex.fill.solid()
    big_hex.fill.fore_color.rgb = COLORS['neon_purple']
    big_hex.fill.fore_color.brightness = 0.7
    big_hex.line.color.rgb = COLORS['neon_purple']
    big_hex.line.width = Pt(3)
    
    # Glowing ring effect
    ring = slide.shapes.add_shape(MSO_SHAPE.DONUT, Inches(2.5), Inches(1), Inches(5), Inches(5))
    ring.fill.solid()
    ring.fill.fore_color.rgb = COLORS['neon_cyan']
    ring.fill.fore_color.brightness = 0.6
    ring.line.color.rgb = COLORS['neon_cyan']
    ring.line.width = Pt(2)
    
    # Add futuristic elements
    add_futuristic_elements(slide, prs)
    add_quantum_particles(slide)
    
    # Title with glow effect (shadow text behind)
    title_glow = slide.shapes.add_textbox(Inches(0.52), Inches(2.52), Inches(9), Inches(1.5))
    tf = title_glow.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(58)
    p.font.bold = True
    p.font.color.rgb = COLORS['neon_cyan']
    p.alignment = PP_ALIGN.CENTER
    
    # Main title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(58)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER
    
    # Subtitle
    subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.2), Inches(9), Inches(1))
    tf = subtitle_box.text_frame
    p = tf.paragraphs[0]
    p.text = subtitle
    p.font.size = Pt(24)
    p.font.color.rgb = COLORS['neon_cyan']
    p.alignment = PP_ALIGN.CENTER
    
    # Decorative line under subtitle
    deco_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3), Inches(5), Inches(4), Inches(0.03))
    deco_line.fill.solid()
    deco_line.fill.fore_color.rgb = COLORS['neon_purple']
    deco_line.line.fill.background()

def add_content_slide(prs, title, bullets):
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add dark background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLORS['bg_dark']
    shape.line.fill.background()
    
    # Add grid overlay
    add_grid_overlay(slide, prs)
    
    # Add futuristic elements
    add_futuristic_elements(slide, prs)
    add_quantum_particles(slide)
    
    # Decorative side bar
    sidebar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.08), prs.slide_height)
    sidebar.fill.solid()
    sidebar.fill.fore_color.rgb = COLORS['neon_purple']
    sidebar.line.fill.background()
    
    # Title with neon glow effect
    title_glow = slide.shapes.add_textbox(Inches(0.52), Inches(0.42), Inches(9), Inches(1))
    tf = title_glow.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(42)
    p.font.bold = True
    p.font.color.rgb = COLORS['neon_cyan']
    
    # Main title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(1))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(42)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    
    # Accent line with gradient effect (multiple rectangles)
    line1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(1.3), Inches(1), Inches(0.04))
    line1.fill.solid()
    line1.fill.fore_color.rgb = COLORS['neon_cyan']
    line1.line.fill.background()
    
    line2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.5), Inches(1.3), Inches(1), Inches(0.04))
    line2.fill.solid()
    line2.fill.fore_color.rgb = COLORS['neon_purple']
    line2.line.fill.background()
    
    line3 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2.5), Inches(1.3), Inches(0.5), Inches(0.04))
    line3.fill.solid()
    line3.fill.fore_color.rgb = COLORS['neon_pink']
    line3.line.fill.background()
    
    # Bullets with custom styling
    content_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.6), Inches(8.5), Inches(5))
    tf = content_box.text_frame
    tf.word_wrap = True
    
    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = f"▸ {bullet}"  # Futuristic arrow bullet
        p.font.size = Pt(22)
        p.font.color.rgb = COLORS['text_light']
        p.space_before = Pt(14)
        p.space_after = Pt(6)

def add_two_column_slide(prs, title, left_title, left_items, right_title, right_items):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    # Dark background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLORS['bg_dark']
    shape.line.fill.background()
    
    # Add grid overlay
    add_grid_overlay(slide, prs)
    
    # Add futuristic elements
    add_futuristic_elements(slide, prs)
    add_quantum_particles(slide)
    
    # Decorative side bar
    sidebar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.08), prs.slide_height)
    sidebar.fill.solid()
    sidebar.fill.fore_color.rgb = COLORS['neon_cyan']
    sidebar.line.fill.background()
    
    # Title with glow
    title_glow = slide.shapes.add_textbox(Inches(0.52), Inches(0.42), Inches(9), Inches(1))
    tf = title_glow.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(42)
    p.font.bold = True
    p.font.color.rgb = COLORS['neon_cyan']
    
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(1))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(42)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    
    # Center divider line (vertical neon)
    divider = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.95), Inches(1.5), Inches(0.02), Inches(5))
    divider.fill.solid()
    divider.fill.fore_color.rgb = COLORS['neon_purple']
    divider.line.fill.background()
    
    # Left column box with border
    left_box_bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.3), Inches(1.4), Inches(4.4), Inches(5.3))
    left_box_bg.fill.solid()
    left_box_bg.fill.fore_color.rgb = RGBColor(20, 30, 50)
    left_box_bg.line.color.rgb = COLORS['neon_cyan']
    left_box_bg.line.width = Pt(1.5)
    
    # Left column title
    left_title_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.6), Inches(4), Inches(0.5))
    tf = left_title_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"⟨ {left_title} ⟩"
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = COLORS['neon_cyan']
    
    # Left column content
    left_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.2), Inches(4.2), Inches(4.3))
    tf = left_box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(left_items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = f"◈ {item}"
        p.font.size = Pt(17)
        p.font.color.rgb = COLORS['text_light']
        p.space_before = Pt(10)
    
    # Right column box with border
    right_box_bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(5.3), Inches(1.4), Inches(4.4), Inches(5.3))
    right_box_bg.fill.solid()
    right_box_bg.fill.fore_color.rgb = RGBColor(20, 30, 50)
    right_box_bg.line.color.rgb = COLORS['neon_purple']
    right_box_bg.line.width = Pt(1.5)
    
    # Right column title
    right_title_box = slide.shapes.add_textbox(Inches(5.5), Inches(1.6), Inches(4), Inches(0.5))
    tf = right_title_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"⟨ {right_title} ⟩"
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = COLORS['neon_purple']
    
    # Right column content
    right_box = slide.shapes.add_textbox(Inches(5.5), Inches(2.2), Inches(4.2), Inches(4.3))
    tf = right_box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(right_items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = f"◈ {item}"
        p.font.size = Pt(17)
        p.font.color.rgb = COLORS['text_light']
        p.space_before = Pt(10)

def add_closing_slide(prs, title, message):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    # Dark background
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLORS['bg_dark']
    shape.line.fill.background()
    
    # Add grid overlay
    add_grid_overlay(slide, prs)
    
    # Large central glowing hexagon
    big_hex = slide.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(2.5), Inches(1.5), Inches(5), Inches(5))
    big_hex.fill.solid()
    big_hex.fill.fore_color.rgb = COLORS['neon_purple']
    big_hex.fill.fore_color.brightness = 0.7
    big_hex.line.color.rgb = COLORS['neon_purple']
    big_hex.line.width = Pt(4)
    
    # Inner hexagon
    inner_hex = slide.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(3.5), Inches(2.5), Inches(3), Inches(3))
    inner_hex.fill.solid()
    inner_hex.fill.fore_color.rgb = COLORS['neon_cyan']
    inner_hex.fill.fore_color.brightness = 0.75
    inner_hex.line.color.rgb = COLORS['neon_cyan']
    inner_hex.line.width = Pt(2)
    
    # Concentric rings
    ring1 = slide.shapes.add_shape(MSO_SHAPE.DONUT, Inches(1.5), Inches(0.5), Inches(7), Inches(7))
    ring1.fill.solid()
    ring1.fill.fore_color.rgb = COLORS['neon_pink']
    ring1.fill.fore_color.brightness = 0.8
    ring1.line.color.rgb = COLORS['neon_pink']
    ring1.line.width = Pt(1)
    
    # Add quantum particles
    add_quantum_particles(slide)
    
    # Add futuristic corner elements
    add_futuristic_elements(slide, prs)
    
    # Title with strong glow
    title_glow = slide.shapes.add_textbox(Inches(0.53), Inches(2.53), Inches(9), Inches(1.5))
    tf = title_glow.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(56)
    p.font.bold = True
    p.font.color.rgb = COLORS['neon_cyan']
    p.alignment = PP_ALIGN.CENTER
    
    # Main title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(56)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER
    
    # Message with futuristic brackets
    msg_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.3), Inches(9), Inches(1))
    tf = msg_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"// {message}"
    p.font.size = Pt(22)
    p.font.color.rgb = COLORS['neon_purple']
    p.alignment = PP_ALIGN.CENTER
    
    # Bottom decorative lines
    for i, color in enumerate([COLORS['neon_cyan'], COLORS['neon_purple'], COLORS['neon_pink']]):
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2 + i * 2), Inches(5.8), Inches(1.5), Inches(0.03))
        line.fill.solid()
        line.fill.fore_color.rgb = color
        line.line.fill.background()

def create_presentation():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Title
    add_title_slide(prs, 
                    "Quantum AI", 
                    "The Convergence of Quantum Computing & Artificial Intelligence")
    
    # Slide 2: What is Quantum AI?
    add_content_slide(prs, "What is Quantum AI?", [
        "Fusion of quantum computing and artificial intelligence",
        "Leverages quantum mechanics principles: superposition & entanglement",
        "Qubits can exist in multiple states simultaneously",
        "Enables exponentially faster computation for certain problems",
        "Aims to solve problems intractable for classical computers"
    ])
    
    # Slide 3: Key Quantum Concepts
    add_content_slide(prs, "Key Quantum Concepts", [
        "Superposition: Qubits exist in 0 and 1 states at once",
        "Entanglement: Qubits linked regardless of distance",
        "Quantum Interference: Amplifying correct answers",
        "Quantum Parallelism: Exploring many solutions simultaneously",
        "Quantum Tunneling: Escaping local minima in optimization"
    ])
    
    # Slide 4: Quantum vs Classical
    add_two_column_slide(prs, "Quantum vs Classical Computing",
                         "Classical Computing", [
                             "Binary bits (0 or 1)",
                             "Sequential processing",
                             "Deterministic operations",
                             "Mature technology",
                             "Good for everyday tasks"
                         ],
                         "Quantum Computing", [
                             "Qubits (0, 1, or both)",
                             "Parallel processing",
                             "Probabilistic operations",
                             "Emerging technology",
                             "Excels at complex problems"
                         ])
    
    # Slide 5: Quantum Machine Learning
    add_content_slide(prs, "Quantum Machine Learning (QML)", [
        "Quantum-enhanced optimization algorithms",
        "Variational Quantum Eigensolvers (VQE)",
        "Quantum Support Vector Machines (QSVM)",
        "Quantum Neural Networks (QNN)",
        "Hybrid classical-quantum approaches",
        "Potential exponential speedup in training ML models"
    ])
    
    # Slide 6: Applications
    add_content_slide(prs, "Quantum AI Applications", [
        "Drug Discovery: Simulating molecular interactions",
        "Financial Modeling: Portfolio optimization & risk analysis",
        "Cryptography: Quantum-resistant encryption",
        "Climate Modeling: Complex weather simulations",
        "Materials Science: Designing new materials",
        "Logistics: Route optimization & supply chain"
    ])
    
    # Slide 7: Major Players
    add_two_column_slide(prs, "Major Players in Quantum AI",
                         "Tech Giants", [
                             "IBM Quantum (127+ qubits)",
                             "Google Quantum AI",
                             "Microsoft Azure Quantum",
                             "Amazon Braket",
                             "Intel Quantum Computing"
                         ],
                         "Startups & Research", [
                             "IonQ (Trapped Ion)",
                             "Rigetti Computing",
                             "D-Wave Systems",
                             "Xanadu (Photonic)",
                             "Research Labs Worldwide"
                         ])
    
    # Slide 8: Current Challenges
    add_content_slide(prs, "Current Challenges", [
        "Quantum Decoherence: Qubits lose quantum properties quickly",
        "Error Correction: High error rates require redundancy",
        "Scalability: Difficult to scale beyond 1000+ qubits",
        "Extreme Cooling: Many systems need near absolute zero",
        "Limited Algorithms: Not all problems benefit from quantum",
        "Talent Gap: Few experts in quantum + AI intersection"
    ])
    
    # Slide 9: Future Outlook
    add_content_slide(prs, "The Future of Quantum AI", [
        "Quantum Advantage: Solving previously unsolvable problems",
        "Fault-Tolerant Quantum Computers by 2030s",
        "Quantum Internet: Secure global quantum networks",
        "AI-Designed Quantum Algorithms",
        "Democratization through cloud quantum services",
        "Revolutionary breakthroughs in science & medicine"
    ])
    
    # Slide 10: Conclusion
    add_closing_slide(prs, 
                      "Questions?",
                      "The quantum revolution in AI is just beginning...")
    
    # Save presentation
    prs.save("Quantum_AI_Presentation.pptx")
    print("✅ Presentation created: Quantum_AI_Presentation.pptx")

if __name__ == "__main__":
    create_presentation()
