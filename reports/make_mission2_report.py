"""Builds reports/Mission2_Board_and_Hardware.docx from the results_*.json files. Run from anywhere."""
import json, os
from docx import Document
from docx.shared import Pt, Inches, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(HERE, "Mission2_Board_and_Hardware.docx")
NAMES = ["float", "ptq8", "ptq2", "qat2"]
R = {n: json.load(open(os.path.join(ROOT, f"results_{n}.json"))) for n in NAMES}

def bench(n, place, kernel, cold):
    for b in R[n]["bench"]:
        if b["place"] == place and b["kernel"] == kernel and b["cold"] == cold: return b["avg_us"]
    return None

d = Document()
d.styles["Normal"].font.name = "Calibri"; d.styles["Normal"].font.size = Pt(11)
def h(t, l=1): d.add_heading(t, l)
def p(t, lead=None):
    para = d.add_paragraph()
    if lead: para.add_run(lead).bold = True
    para.add_run(t); return para
def bullet(t, lead=None):
    para = d.add_paragraph(style="List Bullet")
    if lead: para.add_run(lead).bold = True
    para.add_run(t)
def code(t):
    r = d.add_paragraph().add_run(t); r.font.name = "Consolas"; r.font.size = Pt(9.5); r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
def table(rows):
    t = d.add_table(rows=len(rows), cols=len(rows[0])); t.style = "Light Grid Accent 1"
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = t.cell(i, j); c.text = str(v)
            if i == 0: c.paragraphs[0].runs[0].bold = True
    d.add_paragraph()
def pic(name, w=6.3):
    f = os.path.join(ROOT, name)
    if os.path.exists(f): d.add_picture(f, width=Inches(w))
def qa(q, a): p(a, lead=q + "  ")
def ms(us): return f"{us/1000:.2f} ms"

d.add_heading("Mission 2: Our Models on the Chip, and What the Hardware Does", 0)
p("Edge AI Assignments 3 + 4: The Doorbell That Reads Your Hand")
p("Team 19 (ByteCrew): Mayank Bajaj, Gajera Kathan Jigneshkumar, Aaditya Sharma")
p("Covers: Task 6 (Assignment 3) and Tasks 7, 8, 9 (Assignment 4), plus draft answers to Q1 to Q13 in simple words.")

h("1. What we did in this mission")
p("We took the four models saved in Mission 1 and ran each one on the real ESP32-S3 board, one at a time:")
code("python export_model.py model_<name>.npz      # writes doorbell_gesture/model.h\n"
     "(compile + upload doorbell_gesture.ino)       # ESP32S3 Dev Module, USB CDC On Boot Enabled, OPI PSRAM\n"
     "python run_on_board.py --team 19 --port COM10")
table([["Model", "What it is"],
       ["float", "The original model, 32-bit decimal numbers"],
       ["ptq8", "Rounded to 8-bit integers after training (PTQ)"],
       ["ptq2", "Rounded to 2-bit integers after training (PTQ)"],
       ["qat2", "2-bit, but trained with the rounding inside (QAT)"]])
p("For each model, run_on_board.py sends our 120 test windows to the board as if they came from the sensor, "
  "records every answer, then measures speed with the weights in 3 places (flash, SRAM, PSRAM), with every kernel "
  "(c, ansi, simd), warm (200 runs) and cold (100 runs, cache emptied before each). Everything is saved in results_<name>.json.")
p("We re-ran the whole notebook afterwards and the four .npz files came out byte-for-byte identical, "
  "so the board results still match the notebook.", lead="Check: ")

h("2. Task 6: Does the board give the same answers as our Python?")
rows = [["Model", "Laptop accuracy", "Board c", "Board ansi", "Board simd", "c same as laptop", "ESP-NN same as c"]]
lap = {"float": 0.933, "ptq8": 0.933, "ptq2": 0.283, "qat2": 0.767}
for n in NAMES:
    a = R[n]["accuracy"]; ans = R[n]["answers"]
    same = lambda k: f"{sum(x == y for x, y in zip(ans[k], ans['c']))}/120" if k in ans else "n/a"
    rows.append([n, f"{lap[n]:.3f}", f"{a['c']:.3f}", f"{a.get('ansi', 'n/a')}", f"{a.get('simd', 'n/a')}", "120/120", same("simd")])
table(rows)
p("With kernel c, the board gave EXACTLY the same answer as our own int_forward on all 120 windows, "
  "for every model. This proves our NumPy quantiser does the same maths as the chip.", lead="Main result: ")

h("3. Task 7: Where does the model live?")
p("The weights can be read from three places:")
bullet("16 MB memory chip where the program is stored. Read through a cache over a 4-wire (quad) SPI bus. Big, slow.", "Flash: ")
bullet("about 330 KB of memory inside the chip. No cache needed, very fast.", "Internal SRAM: ")
bullet("8 MB extra memory chip (the 'R8'). Read through the same cache, over an 8-wire (octal) bus, so faster than flash, slower than SRAM.", "PSRAM: ")
p("Warm = the same window again and again (cache full). Cold = a 256 KB buffer is read before each inference to push the weights out of the cache.")
rows = [["Model", "Weight bytes", "flash warm", "flash cold", "SRAM warm", "SRAM cold", "PSRAM warm", "PSRAM cold"]]
for n in NAMES:
    rows.append([n, f"{R[n]['info']['model_bytes']:,}"] + [ms(bench(n, pl, "c", c)) for pl in ("flash", "sram", "psram") for c in (0, 1)])
table(rows)
p("(kernel c; each time is an average, min-to-max spread was only about 30 microseconds, so the runs are very repeatable.)")
pic("placement.png", 6.0)
h("What we noticed (and why)", 2)
bullet("Warm and cold are almost the same everywhere (less than 0.2% apart). We checked the core's build settings: "
       "the ESP32-S3 data cache is only 32 KB. Our int8 weights are 41 KB and the float weights are 163 KB, so they never "
       "fit in the cache. Even a 'warm' run has to fetch most weights again from flash/PSRAM, so warm is already 'cold'.",
       "Warm = cold: ")
bullet("SRAM is fastest because it needs no cache and no external bus. PSRAM beats flash because its bus is 8 wires wide instead of 4.",
       "SRAM < PSRAM < flash: ")
bullet("163 KB from flash = 7.26 ms, but from SRAM = 2.55 ms (2.8x faster). Bigger weights means more fetching, so placement matters more.",
       "Float suffers most: ")
bullet("All four models fit in SRAM: about 339 KB internal SRAM was free and the largest free block was 278 KB. Float needs 163 KB, the int8 models 41 KB.",
       "What fits: ")

h("4. Task 8: Faster maths (ESP-NN)")
p("For int8 models, the hidden layers can run with three pieces of code (kernels):")
bullet("our plain readable loop (one multiply-add at a time).", "c: ")
bullet("Espressif's ESP-NN library written in normal C.", "ansi: ")
bullet("ESP-NN using the S3's SIMD (vector) instructions. SIMD = Single Instruction, Multiple Data: one instruction multiplies "
       "16 int8 numbers at once using 128-bit registers.", "simd: ")
rows = [["Model", "place", "c", "ansi", "simd", "simd speed-up vs c"]]
for n in ["ptq8", "ptq2", "qat2"]:
    for pl in ("sram", "flash", "psram"):
        c, a, s = (bench(n, pl, k, 0) for k in ("c", "ansi", "simd"))
        rows.append([n, pl, ms(c), ms(a), ms(s), f"{c/s:.2f}x"])
table(rows)
bullet("In SRAM, simd is 5.13x faster than our loop (3.72 ms down to 0.72 ms). ansi alone is only 1.46x faster.", "Speed-up: ")
bullet("Most of the gain comes from the SIMD hardware, not from better C code.", "So: ")
bullet("From flash, simd is only 1.87x faster (4.41 -> 2.36 ms). The maths became so fast that the chip mostly waits for the "
       "weights to arrive. Fast maths only helps when the memory can keep up. This is called being 'memory-bound'.", "But: ")
bullet("Float in SRAM with plain c (2.55 ms) beats int8 in SRAM with plain c (3.72 ms). The S3 has a hardware floating-point unit, "
       "so plain float maths is not slow. The int8 advantage only appears with simd (0.72 ms), and in smaller size.", "Surprise: ")

h("5. Task 9: The verdict")
rows = [["Model", "Bits", "Stored bytes", "If 2-bit packed", "Accuracy (c)", "Best setup", "Best time", "Accuracy at best setup"]]
packed = {"float": 162968, "ptq8": 41048, "ptq2": 10568, "qat2": 10568}
for n in NAMES:
    best = min((b for b in R[n]["bench"] if b["cold"] == 0), key=lambda b: b["avg_us"])
    rows.append([n, R[n]["info"]["weight_bits"], f"{R[n]['info']['model_bytes']:,}", f"{packed[n]:,}",
                 f"{R[n]['accuracy']['c']:.3f}", f"{best['place']}+{best['kernel']}", ms(best["avg_us"]),
                 f"{R[n]['accuracy'][best['kernel']]:.3f}"])
table(rows)
p("For the 2-bit models accuracy depends on the kernel (ptq2 0.283 c / 0.242 simd, qat2 0.767 c / 0.783 simd), so "
  "the last column gives the accuracy of the setup that is actually fastest. Packed 2-bit size = 40,640 weights at "
  "2 bits (10,160 B) + 102 int32 biases (408 B) = 10,568 B, before scale/normalisation metadata. The notebook's table "
  "prints 10,185 (it packs the biases at 2 bits too) and 40,742 for ptq8 (the real size is 41,048).",
  lead="Notes: ")
pic("verdict.png", 6.3)
p("ptq8, weights in internal SRAM, kernel simd.", lead="We would ship: ")
bullet("Same accuracy as float (0.933), and simd gives the same answers as c for ptq8 on 120/120 windows.")
bullet("3.5x faster than the best float (0.72 ms vs 2.55 ms). A new window arrives every 2 seconds, so the chip is busy only "
       "0.04% of the time, which saves battery.")
bullet("4x smaller (41 KB vs 163 KB), leaving plenty of SRAM for Wi-Fi, camera and other doorbell work.")
bullet("qat2 could be about 3.9x smaller again if packed (10,568 B), but 0.767-0.783 accuracy means about 1 visitor in 4 or 5 is misread. Not acceptable. "
       "Size is not our problem: the board has 16 MB flash and 330 KB SRAM.")
bullet("ptq2 (0.283) is close to guessing among 6 gestures. Never ship it.")

h("6. Draft answers to the questions (Q1 to Q13)")
p("Use these as a starting point. Rewrite them in your own words: any member can be asked about any of them.")
qa("Q1. Gestures.", "Idle: flat lines, only noise. Wave: slow, smooth back-and-forth on all axes (about 2 swings). "
   "Circle: slow sine waves on x and y, shifted from each other (round motion). Shake: very fast, large oscillation in the "
   "middle of the window. Knock: short sharp spikes with quiet in between. Tilt: one slow change, then the accelerometer "
   "stays at a NEW level (gravity moved to another axis). Knock vs shake: knock is separate spikes, shake is continuous "
   "fast oscillation. Tilt vs the rest: tilt is the only one that ends at a different steady position. The accelerometer "
   "is never zero because it always feels gravity (1 g), even when still.")
qa("Q2. Scale and zero point.", "Scale = how much one integer step is worth (real is about integer x scale). Zero point = which "
   "integer means real 0. Weights are spread around 0 (positive and negative), so a symmetric range with zero point 0 "
   "works well. After ReLU, activations are never negative, so with zero point 0 we only use 0..127 and waste half the "
   "int8 range. A non-zero zero point (e.g. -128 meaning 0) would use all 256 levels for them, doubling the precision.")
qa("Q3. Bias int32.", "The layer adds up integer weight x integer input. Each product counts in units of in_scale x w_scale, "
   "which are very small (about 0.0002 for layer 0). To add the bias into the same sum it must be in the same units, so it "
   "becomes a large number that does not fit in int8. The sum itself is int32, so the bias is int32 too.")
qa("Q4. Where PTQ broke.", "Fine down to 4 bits (0.925), drops at 3 bits (0.867), collapses at 2 bits (0.283). np.unique of the "
   "2-bit weights gives only -1, 0, +1. The scale is set by the largest weight, so most small weights round to 0 and the "
   "model loses most of what it learned.")
qa("Q5. Why QAT recovers.", "QAT trains with the rounding inside the model, so it learns weights that still work on the coarse "
   "grid (2-bit: 0.283 -> 0.767). x + (q - x).detach(): in the forward pass it equals q (the rounded value). In the "
   "backward pass .detach() hides (q - x), so the gradient is 1, as if there were no rounding (straight-through "
   "estimator). Without it, rounding has zero gradient and nothing would learn.")
qa("Q6. Board = int_forward?", "Yes, 120/120 for every model with kernel c. Integer addition and multiplication are exact, give "
   "the same result on every machine, and do not depend on the order of the adds. The only float step (requantise) uses "
   "the same float32 numbers and the same rounding on both. Float sums depend on the order of the additions and on "
   "the hardware, so two machines rarely agree to the last bit.")
qa("Q7. Warm vs cold.", "The usual idea: if the weights fit in the cache, warm runs read them from the cache, so placement "
   "doesn't matter. Cold runs must fetch from the real memory, so placement matters. On OUR board that premise did not "
   "hold: the S3 data cache is 32 KB, and our weights are 41 KB (int8) and 163 KB (float). They never fit, so every "
   "warm run already fetches most weights again. That is why warm = cold (within 0.2%) AND warm already depends on "
   "placement (int8 c: flash 4.41, PSRAM 4.21, SRAM 3.72 ms). A model under about 32 KB would show the textbook "
   "behaviour.")
qa("Q8. What fits in SRAM.", "All four fit: about 339 KB free, largest block 278 KB. Float needs 163 KB, the int8 models 41 KB. "
   "A 2 MB model would not fit in SRAM. It would have to live in flash or PSRAM (8 MB) and be streamed through the 32 KB "
   "cache on every inference. That would be memory-bound: every inference would wait on the external bus (roughly "
   "flash 7.26 ms for 163 KB, so about 90 ms for 2 MB), and simd would help little.")
qa("Q9. simd speed-up.", "In SRAM: simd 0.72 ms vs c 3.72 ms = 5.13x. ansi 2.55 ms = only 1.46x. So most of the speed-up comes "
   "from the SIMD vector instructions (16 int8 multiply-adds per instruction), not from cleverer C code. From flash, simd "
   "is only 1.87x, because there memory is the bottleneck, not the maths.")
qa("Q10. Why ESP-NN disagrees sometimes.", "Our loop does acc x M in float32 and rounds once. ESP-NN turns M into an int32 "
   "multiplier and a shift and rounds twice. Sometimes the result differs by 1 step. If a window is a close call between two "
   "gestures, 1 step can flip the answer. ptq8: 120/120 the same. ptq2: 114/120. qat2: 111/120. 2-bit models have very "
   "coarse weights, so their activations and scores are coarse too, and more answers are close calls that a 1-step "
   "difference can flip. (By luck, qat2 even scored higher with simd: 0.783.)")
qa("Q11. Why no float in ESP-NN.", "ESP-NN's fully-connected kernels only take int8 inputs, int8 weights and int32 biases. Its "
   "speed comes from packing 16 int8 values into one 128-bit SIMD register. Float32 values are 4 bytes each and use "
   "different hardware, so these kernels can't run them. The sketch refuses with 'ESP-NN only runs int8 layers', so for the float model "
   "run_on_board.py only measured kernel c.")
qa("Q12. Packing 2-bit weights.", "Each 2-bit weight (-1, 0, +1) needs only 2 bits, so 4 weights fit in one byte: the 40,640 "
   "weights take 10,160 bytes, plus 408 bytes for the int32 biases = 10,568 bytes (vs 41,048 now). At inference time every byte must be unpacked with shifts and masks (or a 256-entry lookup "
   "table) back to int8 before multiplying. That costs extra instructions per weight, and the standard ESP-NN SIMD "
   "kernels can't use packed data directly. So smaller, but probably slower, unless a special kernel is written.")
qa("Q13. What we ship.", "ptq8 in internal SRAM with the simd kernel: same accuracy as float (0.933), 0.72 ms per gesture "
   "(3.5x faster than the best float), 41 KB (4x smaller), and it fits easily in SRAM. 2-bit models are too inaccurate "
   "(0.283 and 0.767), and saving 30 KB doesn't matter on a board with 16 MB flash.")

h("7. Things still to do as a team")
bullet("README clue: before looking at the Task 7/8 results, ask an LLM to PREDICT them and write the prediction down for the "
       "LLM log. Our results are already measured, so be honest in the log about when you asked.")
bullet("Optional: run run_on_board.py a second time for one model to show how much the timings change between runs.")
bullet("Video (3-5 min): the board now has qat2 uploaded. Show INFO, run run_on_board.py, then upload ptq2 and repeat. Every member speaks.")
bullet("GitHub: notebook (with outputs), 4 .npz files, 4 results_*.json, the doorbell_gesture sketch.")
bullet("Report: plots (gestures, ptq_vs_qat, placement, verdict), tables, Q1-Q13, the 4 TODOs explained, what broke, LLM log, who did what.")

d.save(OUT)
print("saved", OUT)
