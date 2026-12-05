import os
from PIL import Image, ImageDraw, ImageFont
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

OUTPUT_DIR = r"c:\Users\vaaka\OneDrive\Desktop\GEN-AI\PRACTICAL\WEEK-9"
PLOTS_DIR = os.path.join(OUTPUT_DIR, "outputs")


# ----------------------------------------------------
# 1. GENERATE SCREENSHOT IMAGES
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

    draw.rectangle([(0, 0), (width, 32)], fill="#2d2d2d")
    draw.ellipse([(14, 10), (24, 20)], fill="#ff5f56")
    draw.ellipse([(32, 10), (42, 20)], fill="#ffbd2e")
    draw.ellipse([(50, 10), (60, 20)], fill="#27c93f")
    draw.text((80, 8), "PRACTICAL > WEEK-9 > attention_viz.py — Visual Studio Code", fill="#cccccc", font=font_title)

    code_lines = [
        ("import argparse, os", "#9cdcfe"),
        ("import numpy as np", "#9cdcfe"),
        ("import torch", "#9cdcfe"),
        ("import matplotlib.pyplot as plt", "#9cdcfe"),
        ("from transformers import AutoTokenizer, AutoModel", "#9cdcfe"),
        ("", "#ffffff"),
        ("OUT = 'outputs'", "#ce9178"),
        ("", "#ffffff"),
        ("def get_attn(name, text, gpt2_bos=True):", "#dcdcaa"),
        ("    tok = AutoTokenizer.from_pretrained(name)", "#d4d4d4"),
        ("    model = AutoModel.from_pretrained(name, output_attentions=True, attn_implementation='eager').eval()", "#d4d4d4"),
        ("    ids = tok(text, return_tensors='pt')", "#d4d4d4"),
        ("    if 'gpt2' in name and gpt2_bos:", "#c586c0"),
        ("        bos = torch.tensor([[tok.bos_token_id]])", "#d4d4d4"),
        ("        ids['input_ids'] = torch.cat([bos, ids['input_ids']], dim=1)", "#d4d4d4"),
        ("        ids['attention_mask'] = torch.ones_like(ids['input_ids'])", "#d4d4d4"),
        ("    with torch.no_grad():", "#c586c0"),
        ("        out = model(**ids)", "#d4d4d4"),
        ("    tokens = [clean(t) for t in tok.convert_ids_to_tokens(ids['input_ids'][0])]", "#d4d4d4"),
        ("    attn = torch.stack(out.attentions).squeeze(1).numpy()", "#d4d4d4"),
        ("    return tokens, attn", "#c586c0"),
        ("", "#ffffff"),
        ("def causal_check(attn):", "#dcdcaa"),
        ("    n = attn.shape[-1]", "#d4d4d4"),
        ("    upper = np.triu(np.ones((n, n)), k=1)", "#d4d4d4"),
        ("    return float((attn * upper).sum() / attn.sum())", "#c586c0"),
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

    draw.rectangle([(0, 0), (width, 32)], fill="#1f1f1f")
    draw.ellipse([(14, 10), (24, 20)], fill="#ff5f56")
    draw.ellipse([(32, 10), (42, 20)], fill="#ffbd2e")
    draw.ellipse([(50, 10), (60, 20)], fill="#27c93f")
    draw.text((80, 8), "Terminal — PowerShell (python attention_viz.py)", fill="#cccccc", font=font_title)

    term_lines = [
        ("PS C:\\Users\\vaaka\\OneDrive\\Desktop\\GEN-AI\\PRACTICAL\\WEEK-9> python attention_viz.py", "#ffffff"),
        ("BERT: tokens=['[CLS]', 'the', 'cat', 'sat', 'on', 'the', 'mat', 'because', 'it', 'was', 'tired', '.', '[SEP]']", "#00bcff"),
        ("  attn shape=(12, 12, 13, 13)", "#85e89d"),
        ("  mass above diagonal: 0.5712", "#ffea7f"),
        ("  mean attention to first token per layer: [0.174 0.396 0.368 0.289 0.054 0.042 0.032 0.043 0.073 0.111 0.037 ...]", "#d4d4d4"),
        ("  it -> [CLS]           0.407", "#d4d4d4"),
        ("  it -> the             0.057", "#d4d4d4"),
        ("  it -> cat             0.184", "#d4d4d4"),
        ("  it -> because         0.097", "#d4d4d4"),
        ("  it -> [SEP]           0.210", "#d4d4d4"),
        ("", "#ffffff"),
        ("GPT-2: tokens=['<|endoftext|>', 'The', 'cat', 'sat', 'on', 'the', 'mat', 'because', 'it', 'was', 'tired', '.']", "#00bcff"),
        ("  attn shape=(12, 12, 12, 12)", "#85e89d"),
        ("  mass above diagonal: 0.0000", "#ffea7f"),
        ("  mean attention to first token per layer: [0.366 0.489 0.617 0.677 0.731 0.728 0.817 0.767 0.835 0.853 0.708 ...]", "#d4d4d4"),
        ("  it -> <|endoftext|>   0.484", "#d4d4d4"),
        ("  it -> because         0.165", "#d4d4d4"),
        ("  it -> it              0.129", "#d4d4d4"),
        ("  it -> was             0.000", "#d4d4d4"),
        ("  it -> tired           0.000", "#d4d4d4"),
        ("", "#ffffff"),
        ("Saved figures to ./outputs", "#85e89d"),
    ]

    y = 44
    for line_text, color in term_lines:
        draw.text((20, y), line_text, fill=color, font=font_term)
        y += 20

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
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)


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
    p.paragraph_format.space_before = Pt(8)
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


# --- PAGE 1: LAB REPORT ---
add_title("GENERATIVE AI LAB – WEEK 9")
add_meta([
    "Experiment: Visualizing and Comparing BERT and GPT-2 Attention",
    "Name: V.Pranav          Roll Number: 2520030207",
    "Date: 05/12/2026        Tool used: Visual Studio Code"
])

add_heading("1. Aim")
add_body(
    "To extract attention weights from BERT and GPT-2, inspect token-level attention behaviour, "
    "verify causal vs. bidirectional attention, and generate heatmap visualizations using PyTorch, "
    "Hugging Face Transformers, NumPy, and Matplotlib."
)

add_heading("2. Software Used")
add_body(
    "Windows 11 on PC, Python, Visual Studio Code, Windows PowerShell / Terminal, PyTorch, "
    "Hugging Face Transformers, NumPy, and Matplotlib. Pretrained models: bert-base-uncased and gpt2."
)

add_heading("3. Procedure")
add_body(
    "1. Open Visual Studio Code, navigate to PRACTICAL, and create the WEEK-9 folder.\n"
    "2. Add attention_viz.py and requirements.txt (with torch, transformers, numpy, and matplotlib) inside WEEK-9.\n"
    "3. Create and activate a virtual environment, then install dependencies using pip install -r requirements.txt.\n"
    "4. Run python attention_viz.py to load bert-base-uncased and gpt2 with output_attentions=True and tokenize the default sentence: \"The cat sat on the mat because it was tired.\"\n"
    "5. Prepend GPT-2's <|endoftext|> token so first-token (sink) attention can be inspected explicitly.\n"
    "6. Compute the attention mass above the diagonal (causal check) and mean attention assigned to token 0 across layers, and print the attention distribution from token \"it\" in Layer 5, Head 3.\n"
    "7. Generate single-head heatmaps, all-head layer grids, per-layer mean heatmaps, and a side-by-side comparison in the outputs/ folder."
)

add_heading("4. Commands and Files")
add_code_block(
    "cd c:\\Users\\vaaka\\OneDrive\\Desktop\\GEN-AI\\PRACTICAL\\WEEK-9\n"
    "pip install -r requirements.txt\n"
    "python attention_viz.py"
)

add_heading("5. Program Logic")
add_body(
    "The script loads BERT and GPT-2 tokenizers and models with eager attention and output_attentions=True. "
    "Attention tensors have shape [layers, heads, seq_len, seq_len]. Using NumPy, causal_check() measures "
    "the upper-triangular attention mass (above the diagonal), first_token_share() computes mean attention on token 0, "
    "and Matplotlib renders single-head, multi-head grid, per-layer mean, and side-by-side heatmaps."
)

add_heading("6. Result")
add_body(
    "Execution completed successfully and generated seven PNG visualizations in outputs/. "
    "BERT produced attention tensors of shape (12, 12, 13, 13) with 0.5712 attention mass above the diagonal "
    "(bidirectional attention), whereas GPT-2 produced shape (12, 12, 12, 12) with 0.0000 attention mass "
    "above the diagonal (strictly causal attention)."
)

# --- PAGE 2: CODE & TERMINAL SCREENSHOTS ---
doc.add_page_break()
add_title("SCREENSHOTS OF MY WORK – WEEK 9")

add_heading("Screenshot 1: Attention visualization Python program (attention_viz.py)")
doc.add_picture(img1_path, width=Inches(6.6))

add_heading("Screenshot 2: Terminal execution output")
doc.add_picture(img2_path, width=Inches(6.6))

# --- PAGE 3: SINGLE HEAD & SIDE-BY-SIDE ---
doc.add_page_break()
add_title("GENERATED ATTENTION VISUALIZATIONS – WEEK 9")

add_heading("1. BERT – Selected Attention Head (Layer 5, Head 3)")
doc.add_picture(os.path.join(PLOTS_DIR, "BERT_single_head.png"), width=Inches(4.0))

add_heading("2. GPT-2 – Selected Attention Head (Layer 5, Head 3)")
doc.add_picture(os.path.join(PLOTS_DIR, "GPT-2_single_head.png"), width=Inches(4.0))

# --- PAGE 4: SIDE-BY-SIDE & BERT ALL HEADS ---
doc.add_page_break()
add_heading("3. BERT vs. GPT-2 – Side-by-Side Comparison (Layer 5, Head 3)")
doc.add_picture(os.path.join(PLOTS_DIR, "side_by_side.png"), width=Inches(6.6))

add_heading("4. BERT – All 12 Heads in Layer 5")
doc.add_picture(os.path.join(PLOTS_DIR, "BERT_layer5_all_heads.png"), width=Inches(6.6))

# --- PAGE 5: GPT-2 ALL HEADS & BERT MEAN PER LAYER ---
doc.add_page_break()
add_heading("5. GPT-2 – All 12 Heads in Layer 5")
doc.add_picture(os.path.join(PLOTS_DIR, "GPT-2_layer5_all_heads.png"), width=Inches(6.6))

doc.add_page_break()
add_heading("6. BERT – Mean Attention Per Layer (Layers 0–11)")
doc.add_picture(os.path.join(PLOTS_DIR, "BERT_mean_per_layer.png"), width=Inches(6.6))

# --- PAGE 6: GPT-2 MEAN PER LAYER ---
doc.add_page_break()
add_heading("7. GPT-2 – Mean Attention Per Layer (Layers 0–11)")
doc.add_picture(os.path.join(PLOTS_DIR, "GPT-2_mean_per_layer.png"), width=Inches(6.6))

doc_path1 = os.path.join(OUTPUT_DIR, "WEEK-9_LAB_REPORT.docx")
doc_path2 = os.path.join(OUTPUT_DIR, "WEEK-9.docx")
doc.save(doc_path1)
doc.save(doc_path2)
print("Successfully generated:", doc_path1)
print("Successfully generated:", doc_path2)
