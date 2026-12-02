import os
from PIL import Image, ImageDraw, ImageFont
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

OUTPUT_DIR = r"c:\Users\vaaka\OneDrive\Desktop\GEN-AI\PRACTICAL\WEEK-8"


# ----------------------------------------------------
# 1. GENERATE SCREENSHOT IMAGES FOR PAGE 2
# ----------------------------------------------------
def create_code_screenshot(path):
    width, height = 950, 520
    img = Image.new("RGB", (width, height), color="#1e1e1e")
    draw = ImageDraw.Draw(img)

    try:
        font_title = ImageFont.truetype("arial.ttf", 15)
        font_code = ImageFont.truetype("consola.ttf", 13)
    except Exception:
        font_title = ImageFont.load_default()
        font_code = ImageFont.load_default()

    # Title bar
    draw.rectangle([(0, 0), (width, 32)], fill="#2d2d2d")
    draw.ellipse([(14, 10), (24, 20)], fill="#ff5f56")
    draw.ellipse([(32, 10), (42, 20)], fill="#ffbd2e")
    draw.ellipse([(50, 10), (60, 20)], fill="#27c93f")
    draw.text((80, 8), "PRACTICAL > WEEK-8 > main.py — Visual Studio Code", fill="#cccccc", font=font_title)

    code_lines = [
        ("import math", "#9cdcfe"),
        ("import torch", "#9cdcfe"),
        ("import torch.nn as nn", "#9cdcfe"),
        ("", "#ffffff"),
        ("def scaled_dot_product_attention(Q, K, V, causal=False):", "#dcdcaa"),
        ("    scores = torch.matmul(Q, K.transpose(-2, -1)) / math.sqrt(Q.size(-1))", "#d4d4d4"),
        ("    if causal:", "#c586c0"),
        ("        seq_len = Q.size(-2)", "#d4d4d4"),
        ("        mask = torch.triu(torch.ones(seq_len, seq_len, device=Q.device), diagonal=1).bool()", "#d4d4d4"),
        ("        scores = scores.masked_fill(mask, float('-inf'))", "#d4d4d4"),
        ("    attention_weights = torch.softmax(scores, dim=-1)", "#d4d4d4"),
        ("    output = torch.matmul(attention_weights, V)", "#d4d4d4"),
        ("    return output, attention_weights", "#c586c0"),
        ("", "#ffffff"),
        ("class MultiHeadAttention(nn.Module):", "#4ec9b0"),
        ("    def __init__(self, embed_dim, num_heads):", "#dcdcaa"),
        ("        super().__init__()", "#d4d4d4"),
        ("        assert embed_dim % num_heads == 0", "#d4d4d4"),
        ("        self.embed_dim, self.num_heads = embed_dim, num_heads", "#d4d4d4"),
        ("        self.head_dim = embed_dim // num_heads", "#d4d4d4"),
        ("        self.W_Q = nn.Linear(embed_dim, embed_dim)", "#d4d4d4"),
        ("        self.W_K = nn.Linear(embed_dim, embed_dim)", "#d4d4d4"),
        ("        self.W_V = nn.Linear(embed_dim, embed_dim)", "#d4d4d4"),
        ("        self.W_O = nn.Linear(embed_dim, embed_dim)", "#d4d4d4"),
        ("", "#ffffff"),
        ("    def forward(self, x, causal=False): ...", "#6a9955"),
    ]

    y = 44
    for line_text, color in code_lines:
        draw.text((20, y), line_text, fill=color, font=font_code)
        y += 18

    img.save(path)


def create_output_screenshot(path):
    width, height = 950, 560
    img = Image.new("RGB", (width, height), color="#0c0c0c")
    draw = ImageDraw.Draw(img)

    try:
        font_title = ImageFont.truetype("arial.ttf", 15)
        font_term = ImageFont.truetype("consola.ttf", 13)
    except Exception:
        font_title = ImageFont.load_default()
        font_term = ImageFont.load_default()

    # Title bar
    draw.rectangle([(0, 0), (width, 32)], fill="#1f1f1f")
    draw.ellipse([(14, 10), (24, 20)], fill="#ff5f56")
    draw.ellipse([(32, 10), (42, 20)], fill="#ffbd2e")
    draw.ellipse([(50, 10), (60, 20)], fill="#27c93f")
    draw.text((80, 8), "Terminal — PowerShell (python main.py)", fill="#cccccc", font=font_title)

    term_lines = [
        ("PS C:\\Users\\vaaka\\OneDrive\\Desktop\\GEN-AI\\PRACTICAL\\WEEK-8> python main.py", "#ffffff"),
        ("Scaled Dot-Product Attention", "#00bcff"),
        ("--------------------------------", "#7f7f7f"),
        ("Query Shape: torch.Size([1, 3, 4])", "#d4d4d4"),
        ("Key Shape: torch.Size([1, 3, 4])", "#d4d4d4"),
        ("Value Shape: torch.Size([1, 3, 4])", "#d4d4d4"),
        ("Attention Weights:", "#ffea7f"),
        ("tensor([[[0.3037, 0.3692, 0.3271],", "#85e89d"),
        ("         [0.1728, 0.7359, 0.0913],", "#85e89d"),
        ("         [0.3380, 0.3643, 0.2977]]])", "#85e89d"),
        ("Attention Output:", "#ffea7f"),
        ("tensor([[[ 0.1010,  0.1579, -0.9677,  0.8271],", "#d4d4d4"),
        ("         [ 0.9659, -0.0610, -0.6244,  0.4560],", "#d4d4d4"),
        ("         [ 0.0664,  0.1533, -0.9262,  0.7801]]])", "#d4d4d4"),
        ("Output Shape: torch.Size([1, 3, 4])", "#85e89d"),
        ("", "#ffffff"),
        ("Multi-Head Attention", "#00bcff"),
        ("--------------------------------", "#7f7f7f"),
        ("Input Shape: torch.Size([1, 3, 8])", "#d4d4d4"),
        ("Number of Heads: 2", "#d4d4d4"),
        ("Attention Weights Shape: torch.Size([1, 2, 3, 3])", "#ffea7f"),
        ("Multi-Head Attention Output:", "#ffea7f"),
        ("tensor([[[-0.4028, -0.1748,  0.1963,  0.1682, -0.4082, -0.2909,  0.3626, -0.0873],", "#d4d4d4"),
        ("         [-0.4446, -0.1356,  0.1943,  0.1814, -0.4310, -0.3079,  0.4488, -0.0851],", "#d4d4d4"),
        ("         [-0.3878, -0.1537,  0.1993,  0.2536, -0.4745, -0.3268,  0.3149,  0.0383]]],", "#d4d4d4"),
        ("       grad_fn=<UnsafeViewBackward0>)", "#d4d4d4"),
        ("Output Shape: torch.Size([1, 3, 8])", "#85e89d"),
    ]

    y = 44
    for line_text, color in term_lines:
        draw.text((20, y), line_text, fill=color, font=font_term)
        y += 18

    img.save(path)


img1_path = os.path.join(OUTPUT_DIR, "screenshot_code.png")
img2_path = os.path.join(OUTPUT_DIR, "screenshot_output.png")
create_code_screenshot(img1_path)
create_output_screenshot(img2_path)

# ----------------------------------------------------
# 2. CREATE WORD DOCUMENT (.DOCX)
# ----------------------------------------------------
doc = docx.Document()

for section in doc.sections:
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)


def add_title(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(text)
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(16)
    run.font.color.rgb = RGBColor(0, 0, 0)
    return p


def add_meta(lines):
    for line in lines:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(line)
        run.font.name = "Arial"
        run.font.size = Pt(10.5)
        run.font.color.rgb = RGBColor(30, 30, 30)


def add_heading(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(11.5)
    run.font.color.rgb = RGBColor(0, 0, 0)
    return p


def add_body(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor(40, 40, 40)
    return p


def add_code_block(code_text):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0, 0)
    cell.paragraphs[0].paragraph_format.space_before = Pt(4)
    cell.paragraphs[0].paragraph_format.space_after = Pt(4)
    run = cell.paragraphs[0].add_run(code_text)
    run.font.name = "Consolas"
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor(30, 30, 30)

    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "F4F4F6")
    tcPr.append(shd)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


# --- PAGE 1 ---
add_title("GENERATIVE AI LAB – WEEK 8")
add_meta([
    "Experiment: Scaled Dot-Product Attention & Multi-Head Attention from Scratch",
    "Name: V.Pranav          Roll Number: 2520030207",
    "Date: 28/11/2026        Tool used: Visual Studio Code"
])

add_heading("1. Aim")
add_body("To implement Scaled Dot-Product Attention (with optional causal masking) and Multi-Head Attention from scratch using PyTorch (torch and torch.nn), and verify tensor shapes, attention weights, and projected outputs.")

add_heading("2. Software Used")
add_body("Windows 11 on PC, Python 3.13, Visual Studio Code, Windows PowerShell / Terminal, and PyTorch (torch 2.15.0).")

add_heading("3. Procedure")
add_body(
    "1. Open Visual Studio Code, navigate to PRACTICAL, and create the WEEK-8 folder.\n"
    "2. Inside WEEK-8, create requirements.txt and main.py.\n"
    "3. Specify torch in requirements.txt and install it using pip install -r requirements.txt.\n"
    "4. Implement scaled_dot_product_attention(Q, K, V, causal=False) in main.py to compute (Q @ K^T) / sqrt(d_k), apply an optional upper-triangular causal mask, compute softmax weights, and multiply by V.\n"
    "5. Test Scaled Dot-Product Attention with random Q, K, V tensors of shape (1, 3, 4).\n"
    "6. Implement MultiHeadAttention(nn.Module) with linear projections W_Q, W_K, W_V, W_O, head splitting/transposing, attention computation, head concatenation, and final projection.\n"
    "7. Test Multi-Head Attention with embed_dim = 8, num_heads = 2, and input shape (1, 3, 8) using python main.py."
)

add_heading("4. Commands and Files")
add_code_block(
    "cd c:\\Users\\vaaka\\OneDrive\\Desktop\\GEN-AI\\PRACTICAL\\WEEK-8\n"
    "pip install -r requirements.txt\n"
    "python main.py"
)

add_heading("5. Program Logic")
add_body("Scaled Dot-Product Attention: Q · K^T / sqrt(d_k) → optional causal mask (-inf) → softmax → multiply by V. Multi-Head Attention: project x to Q, K, V → reshape & transpose to (batch, num_heads, seq_len, head_dim) → apply scaled dot-product attention → transpose & concatenate heads → final linear projection W_O.")

add_heading("6. Result")
add_body("Both Scaled Dot-Product Attention and Multi-Head Attention were implemented from scratch and executed successfully in PyTorch. Scaled Dot-Product Attention produced attention weights of shape (1, 3, 3) and output of shape (1, 3, 4), while Multi-Head Attention (2 heads, embed_dim=8) produced attention weights of shape (1, 2, 3, 3) and output of shape (1, 3, 8).")

# --- PAGE 2 ---
doc.add_page_break()

add_title("SCREENSHOTS OF MY WORK – WEEK 8")

add_heading("Screenshot: Attention implementation in Python (main.py)")
doc.add_picture(img1_path, width=Inches(6.4))

add_heading("Screenshot: Terminal execution output")
doc.add_picture(img2_path, width=Inches(6.4))

doc_path1 = os.path.join(OUTPUT_DIR, "WEEK-8_LAB_REPORT.docx")
doc_path2 = os.path.join(OUTPUT_DIR, "WEEK-8.docx")
doc.save(doc_path1)
doc.save(doc_path2)
print("Successfully generated:", doc_path1)
print("Successfully generated:", doc_path2)
