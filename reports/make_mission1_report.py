"""Builds reports/Mission1_Setup_and_Quantiser.docx (and .pdf via MS Word). Run from the project folder."""
import os, sys
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(HERE, "Mission1_Setup_and_Quantiser.docx")

d = Document()
st = d.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(11)

def h(text, lvl=1): d.add_heading(text, lvl)
def p(text, bold_lead=None):
    para = d.add_paragraph()
    if bold_lead: para.add_run(bold_lead).bold = True
    para.add_run(text); return para
def bullet(text, bold_lead=None):
    para = d.add_paragraph(style="List Bullet")
    if bold_lead: para.add_run(bold_lead).bold = True
    para.add_run(text)
def code(text):
    para = d.add_paragraph(); r = para.add_run(text)
    r.font.name = "Consolas"; r.font.size = Pt(9.5); r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
def table(rows, header=True):
    t = d.add_table(rows=len(rows), cols=len(rows[0])); t.style = "Light Grid Accent 1"
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = t.cell(i, j); c.text = str(v)
            if header and i == 0: c.paragraphs[0].runs[0].bold = True
    d.add_paragraph()
def box(title, text):
    p(text, bold_lead=title + " ")

title = d.add_heading("Mission 1: Board Setup and Our Own Quantiser", 0)
p("Edge AI Assignments 3 + 4: The Doorbell That Reads Your Hand").alignment = WD_ALIGN_PARAGRAPH.LEFT
p("Team 19 (ByteCrew): Mayank Bajaj, Gajera Kathan Jigneshkumar, Aaditya Sharma")
p("Covers: setup, Tasks 1 to 5 (Assignment 3 part). Written in simple words so any member can explain it.")

h("1. What is this project about? (the big picture)")
p("We are building a smart doorbell. Instead of pressing a button, a visitor makes a gesture "
  "(idle, wave, circle, shake, knock, tilt). A motion sensor (accelerometer + gyroscope, 6 numbers) "
  "is read 50 times a second. Every 2 seconds we get a 'window' of 100 readings x 6 channels = 600 numbers. "
  "A small neural network running ON the ESP32-S3 chip (no internet, no cloud) must say which gesture it was.")
p("The chip is small and slow compared with a laptop, so the main job of Assignment 3 is to make the model "
  "small: turn its 32-bit decimal numbers (floats) into small 8-bit (or even 2-bit) whole numbers (integers). "
  "This is called quantisation.")

h("2. Setting up the tools")
table([
    ["What", "What we did", "Why"],
    ["Arduino IDE", "Already installed. Added Espressif's board link in its settings.", "The IDE does not know the ESP32 chip by default."],
    ["ESP32 core", "Installed 'esp32 by Espressif Systems' version 3.3.13", "README asks for 3.x. Version 4.0.0 exists but the kit was written for 3.x, so we stayed safe."],
    ["Board settings", "Board: ESP32S3 Dev Module, USB CDC On Boot: Enabled, PSRAM: OPI PSRAM", "CDC = the USB port works as a serial port. OPI PSRAM turns on the extra 8 MB memory chip (the 'R8' in N16R8)."],
    ["Board port", "COM10 (USB Serial Device)", "The other COM ports are Bluetooth, not our board."],
    ["Python", "Python 3.13 + numpy, pyserial, matplotlib, torch; installed jupyter", "README says 3.10-3.12, but everything worked on 3.13."],
])

h("3. First board check (demo model)")
p("We uploaded the sketch with the teacher's demo model and asked the board for INFO. The board answered:")
table([
    ["Item", "Value", "Meaning"],
    ["model", "demo (int8, 8-bit)", "The test model that ships with the kit"],
    ["model_bytes", "41,048", "Size of weights + biases"],
    ["cpu_mhz", "240", "Chip speed"],
    ["sram_free", "339,048 bytes", "Fast internal memory free"],
    ["psram_size", "8,388,608 bytes (8 MB)", "Extra external memory is working"],
])
p("Demo model accuracy on our 120 test windows: 0.833 with all three kernels (c, ansi, simd), and all three "
  "gave the same answers. The fastest run was about 0.72 ms (SRAM + simd) and the slowest about 4.4 ms (flash + c). "
  "This is only a board check; the real measurements come in Mission 2 with our own models.")

h("Problem we hit and how we fixed it", 2)
p("The first run_on_board.py failed with: 'expected prediction 0, got S 0'.", "What broke: ")
p("The board sent back its summary: why=timeout frames_ok=0. So the board received our data but never "
  "got one complete window. Each window is sent as one frame of 1,213 bytes. When we sent the same frame in "
  "small pieces (64 or 256 bytes) it worked perfectly.", "How we found it: ")
p("The ESP32-S3's built-in USB serial port ('Hardware CDC') has a small receive buffer. When all 1,213 bytes "
  "arrived in one burst, some bytes were lost, so the frame was never complete.", "Why: ")
p("In board_link.py (the README says we may extend it) we now send each frame in 256-byte chunks with a "
  "tiny pause. After this, all 120 windows streamed correctly.", "Fix: ")

h("4. Task 1: Looking at the sensor data")
p("Our data comes from team number 19: 600 training windows and 120 test windows, each 100 x 6 raw int16 numbers. "
  "Accelerometer: 8192 counts = 1 g. Gyroscope: 65.5 counts = 1 degree/second. "
  "The accelerometer is never zero even when idle because gravity (1 g) always pulls on it.")
if os.path.exists(os.path.join(ROOT, "gestures.png")):
    d.add_picture(os.path.join(ROOT, "gestures.png"), width=Inches(6.3))

h("5. Task 2: The float model")
p("A small network called an MLP: 600 inputs -> 64 -> 32 -> 6 outputs (one per gesture). "
  "First every channel is normalised (subtract its mean, divide by its standard deviation) so all 6 channels "
  "have similar sizes.")
table([["Parameters", "Size as float32", "Accuracy on 120 test windows"],
       ["40,742", "162,968 bytes", "0.933 (93.3%)"]])
p("This 0.933 is our baseline: every smaller version is compared with it.")

h("6. Task 3: Our own quantiser (TODOs 1-3)")
h("Key ideas in simple words", 2)
bullet("one number that says how much one integer step is worth. Real value is approximately integer x scale.", "Scale: ")
bullet("the integer that stands for real 0. We use 0 (symmetric), so +x and -x are mirror images.", "Zero point: ")
bullet("one scale for the whole weight matrix.", "Per-tensor: ")
bullet("int8 holds -128..127. We use only -127..127 so the range is symmetric.", "int8: ")

h("TODO 1: quantise_tensor(W, bits)", 2)
code("qmax  = 2**(bits-1) - 1\nscale = max|W| / qmax\nWq    = clip(floor(W/scale + 0.5), -qmax, qmax) as int8")
bullet("qmax is the biggest integer allowed: 127 for 8 bits, 1 for 2 bits (one bit is the sign).")
bullet("The scale makes the largest weight land exactly on qmax, so nothing is cut off.")
bullet("W/scale says 'how many steps'. floor(x+0.5) rounds to the nearest step, the SAME way the board rounds.")
bullet("Check passed: largest error 0.0012437 = exactly scale/2 (the most rounding can be off). At 2 bits only -1, 0, +1 are used.")

h("TODO 2a: calibrate(params, Xcal)", 2)
code("for each layer: remember max|input|, then run the layer (+ ReLU on hidden layers)")
bullet("Weights are known, but activations (numbers flowing between layers) change with each input. So we MEASURE them on 300 training windows.")
bullet("Our ranges: 10.51 into layer 0, 30.77 into layer 1, 44.5 into layer 2.")

h("TODO 2b: quantise(params, act_max, bits)", 2)
code("Wq, w_scale = quantise_tensor(W, bits)\nin_scale    = act_max[i] / 127\nbq          = round(b / (in_scale * w_scale))  as int32")
bullet("in_scale: scale of the 8-bit numbers coming INTO the layer. Activations are always 8-bit; only weights change bits.")
bullet("Why the bias is int32: inside a layer we add up (integer weight x integer input). Each of those counts in units of "
       "in_scale x w_scale. To add the bias into the same sum, it must be in the same tiny units, which makes it a big number. "
       "Too big for int8, so it is int32, the same type as the sum.")

h("TODO 3: int_forward(layers, Xq): integer maths with a float32 rescale", 2)
p("The notebook calls this 'integer-only', but strictly the multiply-adds and bias are int32, while each hidden "
  "layer is rescaled with one float32 multiply and the final scores are float32, exactly as on the chip.",
  "Precise wording: ")
code("acc = int32(A) @ int32(Wq).T + bq          # exact integer sum\n"
     "hidden: A = clip(floor(acc * M + 0.5), 0, 127)   M = in_scale*w_scale/next_in_scale (float32)\n"
     "last:   scores = acc * in_scale * w_scale")
bullet("We convert to int32 BEFORE multiplying: 127 x 127 = 16,129 already overflows int8, and we add 600 of them.")
bullet("M converts the sum into the next layer's 8-bit units. clip(0..127) also does the ReLU (negatives become 0).")
bullet("We copied the board's maths exactly (float32, same rounding), so the board should give identical answers with kernel c.")
p("float 0.933, int8 0.933, same answer on 98.3% of windows. This is the most important check: our quantiser works.", "Result: ")

h("7. Task 4: How low can we go? (PTQ)")
p("PTQ (post-training quantisation) = train normally, THEN round the weights. We tried 8, 6, 4, 3 and 2 bits.")
h("8. Task 5: The rescue (QAT, TODO 4)")
p("QAT (quantisation-aware training) = keep training a little while the rounding is happening INSIDE the model, "
  "so the model learns to live with it.")
code("q = clip(floor(x/scale + 0.5), -qmax, qmax) * scale\nreturn x + (q - x).detach()")
bullet("Forward pass: x + q - x = q, so the model sees the rounded value.")
bullet("Backward pass: .detach() hides (q - x) from the gradient, so the gradient is 1, as if there were no rounding. "
       "This is the straight-through estimator (STE). Without it, rounding has zero slope almost everywhere and nothing would learn.")
table([
    ["Weight bits", "8", "6", "4", "3", "2"],
    ["PTQ accuracy", "0.933", "0.942", "0.925", "0.867", "0.283"],
    ["QAT accuracy", "0.950", "0.958", "0.933", "0.925", "0.767"],
])
if os.path.exists(os.path.join(ROOT, "ptq_vs_qat.png")):
    d.add_picture(os.path.join(ROOT, "ptq_vs_qat.png"), width=Inches(5.5))
p("PTQ is fine down to 4 bits, drops at 3, and collapses at 2 bits (0.283, close to guessing among 6). "
  "With 2 bits every weight is only -1, 0 or +1, and small weights all become 0. QAT recovers 2-bit to 0.767 "
  "because the model re-learns weights that still work on that coarse grid.", "What it means: ")

h("9. Files produced")
table([
    ["File", "What"],
    ["doorbell_gesture.ipynb", "Notebook with TODOs done and outputs saved (TEAM = 19)"],
    ["model_float.npz, model_ptq8.npz, model_ptq2.npz, model_qat2.npz", "The four models for the board (Task 6)"],
    ["gestures.png, ptq_vs_qat.png", "Plots for the report"],
    ["board_link.py", "Fixed: sends frames in 256-byte chunks"],
    ["results_demo.json", "Board check with the demo model (not for the report)"],
])

h("10. Questions the teacher may ask (short answers)")
for q, a in [
    ("What is a scale?", "How much real value one integer step is worth: real is approximately integer x scale."),
    ("Why is the bias int32?", "It is added to the int32 sum, which counts in tiny units of in_scale x w_scale, so the bias becomes a large number."),
    ("What does the straight-through estimator do?", "It uses the rounded value going forward but pretends the rounding was not there going backward, so gradients still flow."),
    ("Why does 8-bit match float?", "With 255 levels the rounding error (scale/2) is tiny compared with the weights."),
    ("Why does 2-bit PTQ fail?", "Only 3 values (-1, 0, +1): most small weights become 0 and the model loses its information."),
]:
    p(a, bold_lead="Q: " + q + "  A: ")

h("Next: Mission 2")
p("Export each of the four models, upload it, and run run_on_board.py (Task 6). Then use those results to study memory "
  "placement (Task 7), ESP-NN speed-up (Task 8) and the final choice (Task 9).")

d.save(OUT)
print("saved", OUT)
