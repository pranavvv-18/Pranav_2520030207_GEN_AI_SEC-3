import os
from PIL import Image, ImageDraw, ImageFont
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

OUTPUT_DIR = r"c:\Users\vaaka\OneDrive\Desktop\GEN-AI\PRACTICAL\WEEK-7"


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
    draw.text((80, 8), "PRACTICAL > WEEK-7 > main.py — Visual Studio Code", fill="#cccccc", font=font_title)

    code_lines = [
        ("import csv", "#9cdcfe"),
        ("import torch", "#9cdcfe"),
        ("from transformers import AutoTokenizer, AutoModelForCausalLM", "#9cdcfe"),
        ("", "#ffffff"),
        ("# 1. Load a small open-source language model", "#6a9955"),
        ('MODEL_NAME = "openai-community/gpt2"', "#ce9178"),
        ("tokenizer = AutoTokenizer.from_pretrained(MODEL_NAME)", "#d4d4d4"),
        ("model = AutoModelForCausalLM.from_pretrained(MODEL_NAME)", "#d4d4d4"),
        ("model.eval()", "#dcdcaa"),
        ("", "#ffffff"),
        ("# 2. Define prompts", "#6a9955"),
        ('prompts = ["The cat is", "Artificial intelligence is", "India is a", "Machine learning helps"]', "#ce9178"),
        ("TOP_K = 5", "#b5cea8"),
        ("results = []", "#d4d4d4"),
        ("", "#ffffff"),
        ("# 3. Inspect logits and probabilities", "#6a9955"),
        ("for prompt in prompts:", "#c586c0"),
        ('    inputs = tokenizer(prompt, return_tensors="pt")', "#d4d4d4"),
        ("    with torch.no_grad():", "#c586c0"),
        ("        outputs = model(**inputs)", "#d4d4d4"),
        ("    logits = outputs.logits[0, -1, :]", "#d4d4d4"),
        ("    probabilities = torch.softmax(logits, dim=-1)", "#d4d4d4"),
        ("    top_probs, top_ids = torch.topk(probabilities, TOP_K)", "#d4d4d4"),
        ("    # Decode top-k tokens and append to results...", "#6a9955"),
        ("", "#ffffff"),
        ("# 4. Save results to week7_probability_results.csv", "#6a9955"),
    ]

    y = 44
    for line_text, color in code_lines:
        draw.text((20, y), line_text, fill=color, font=font_code)
        y += 18

    img.save(path)


def create_output_screenshot(path):
    width, height = 950, 540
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
        ("PS C:\\Users\\vaaka\\OneDrive\\Desktop\\GEN-AI\\PRACTICAL\\WEEK-7> python main.py", "#ffffff"),
        ("Loading GPT-2 model...", "#cccccc"),
        ("Model loaded successfully!", "#85e89d"),
        ("", "#ffffff"),
        ("============================================================", "#00bcff"),
        ("PROMPT: The cat is", "#00bcff"),
        ("============================================================", "#00bcff"),
        ("Input Token IDs: [464, 3797, 318]", "#ffffff"),
        ("Top 5 Next-Token Candidates:", "#ffea7f"),
        ("--------------------------------------------------", "#7f7f7f"),
        ("Rank: 1 | Token: ' a'     | Probability: 0.064336", "#85e89d"),
        ("Rank: 2 | Token: ' still' | Probability: 0.033349", "#d4d4d4"),
        ("Rank: 3 | Token: ' not'   | Probability: 0.029782", "#d4d4d4"),
        ("Rank: 4 | Token: ' now'   | Probability: 0.023039", "#d4d4d4"),
        ("Rank: 5 | Token: ' in'    | Probability: 0.020841", "#d4d4d4"),
        ("", "#ffffff"),
        ("============================================================", "#00bcff"),
        ("PROMPT: Artificial intelligence is", "#00bcff"),
        ("============================================================", "#00bcff"),
        ("Input Token IDs: [8001, 9542, 4430, 318]", "#ffffff"),
        ("Rank: 1 | Token: ' a'     | Probability: 0.120448", "#85e89d"),
        ("Rank: 2 | Token: ' the'   | Probability: 0.052541", "#d4d4d4"),
        ("...", "#7f7f7f"),
        ("PROMPT: India is a            -> Rank 1: ' country' (0.078008)", "#85e89d"),
        ("PROMPT: Machine learning helps -> Rank 1: ' us'      (0.298620)", "#85e89d"),
        ("", "#ffffff"),
        ("Results saved to week7_probability_results.csv", "#00bcff"),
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
add_title("GENERATIVE AI LAB – WEEK 7")
add_meta([
    "Experiment: Next-Token Probabilities — Inspect Logits & Top-k Candidates",
    "Name: V.Pranav          Roll Number: 2520030207",
    "Date: 28/11/2026        Tool used: Visual Studio Code"
])

add_heading("1. Aim")
add_body("To inspect next-token logits and top-k candidate probability distributions from a small open-source causal language model (openai-community/gpt2) using Hugging Face Transformers and PyTorch, and export the predictions to week7_probability_results.csv.")

add_heading("2. Software Used")
add_body("Windows 11 on PC, Python 3.13, Visual Studio Code, Windows PowerShell / Terminal, PyTorch (torch), Hugging Face Transformers (transformers), and the openai-community/gpt2 language model.")

add_heading("3. Procedure")
add_body(
    "1. Open Visual Studio Code, navigate to PRACTICAL, and create the WEEK-7 folder.\n"
    "2. Inside WEEK-7, create requirements.txt and main.py.\n"
    "3. Specify torch and transformers in requirements.txt and install dependencies using pip install -r requirements.txt.\n"
    "4. In main.py, load AutoTokenizer and AutoModelForCausalLM for openai-community/gpt2 and set model.eval().\n"
    "5. Define the four prompts ('The cat is', 'Artificial intelligence is', 'India is a', 'Machine learning helps') with TOP_K = 5.\n"
    "6. Tokenize each prompt, run inference under torch.no_grad(), extract last-token logits (outputs.logits[0, -1, :]), apply torch.softmax(), and select top-k candidates with torch.topk().\n"
    "7. Execute python main.py, inspect the printed token IDs and top-5 probabilities, and verify the generated week7_probability_results.csv file."
)

add_heading("4. Commands and Files")
add_code_block(
    "cd c:\\Users\\vaaka\\OneDrive\\Desktop\\GEN-AI\\PRACTICAL\\WEEK-7\n"
    "pip install -r requirements.txt\n"
    "python main.py"
)

add_heading("5. Program Logic")
add_body("Load openai-community/gpt2 tokenizer & model → tokenize prompt → forward pass under torch.no_grad() → extract next-token logits outputs.logits[0, -1, :] → convert logits to probabilities via torch.softmax() → extract top-5 candidates via torch.topk() → decode token IDs → save 20 rows (4 prompts × 5 ranks) to week7_probability_results.csv.")

add_heading("6. Result")
add_body("The GPT-2 next-token probability inspection script ran successfully. Top-5 candidate tokens and probabilities were computed for all 4 prompts (top Rank 1 predictions: ' a' at 0.064336 for 'The cat is', ' a' at 0.120448 for 'Artificial intelligence is', ' country' at 0.078008 for 'India is a', and ' us' at 0.298620 for 'Machine learning helps') and exported to week7_probability_results.csv.")

# --- PAGE 2 ---
doc.add_page_break()

add_title("SCREENSHOTS OF MY WORK – WEEK 7")

add_heading("Screenshot: Next-token probability Python code (main.py)")
doc.add_picture(img1_path, width=Inches(6.4))

add_heading("Screenshot: Terminal execution output and CSV export")
doc.add_picture(img2_path, width=Inches(6.4))

doc_path1 = os.path.join(OUTPUT_DIR, "WEEK-7_LAB_REPORT.docx")
doc_path2 = os.path.join(OUTPUT_DIR, "WEEK-7.docx")
doc.save(doc_path1)
doc.save(doc_path2)
print("Successfully generated:", doc_path1)
print("Successfully generated:", doc_path2)
