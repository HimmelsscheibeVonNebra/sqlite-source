#!/usr/bin/env python3
# week01.pptx QA: text overflow estimate + out-of-bounds + rough overlap check
import sys
from pptx import Presentation
from pptx.util import Emu

EMU_IN = 914400.0
prs = Presentation(sys.argv[1] if len(sys.argv) > 1 else "../decks/week01.pptx")
SW, SH = prs.slide_width / EMU_IN, prs.slide_height / EMU_IN

def walk(shapes):
    for s in shapes:
        if s.shape_type == 6:
            yield from walk(s.shapes)
        else:
            yield s

issues = 0
for idx, slide in enumerate(prs.slides, 1):
    for s in walk(slide.shapes):
        try:
            x, y = s.left / EMU_IN, s.top / EMU_IN
            w, h = s.width / EMU_IN, s.height / EMU_IN
        except (TypeError, AttributeError):
            continue
        if x < -0.05 or y < -0.05 or x + w > SW + 0.05 or y + h > SH + 0.05:
            print(f"[p{idx}] OUT-OF-BOUNDS {s.shape_id} ({x:.2f},{y:.2f},{w:.2f},{h:.2f})")
            issues += 1
        if not getattr(s, "has_text_frame", False):
            continue
        tf = s.text_frame
        # estimate rendered height: for each paragraph, chars-per-line by width/fontsize
        total_h = 0.0
        for para in tf.paragraphs:
            txt = "".join(r.text for r in para.runs)
            if not txt:
                total_h += 0.12
                continue
            fs = None
            for r in para.runs:
                if r.font.size:
                    fs = r.font.size.pt
                    break
            fs = fs or 14.0
            # CJK glyph ~ full-width: width ≈ fs pt; latin ~0.55*fs
            cjk = sum(1 for ch in txt if ord(ch) > 0x2E80)
            lat = len(txt) - cjk
            est_w_in = (cjk * fs + lat * fs * 0.56) / 72.0
            usable = max(w - 0.06, 0.2)
            lines = max(1, -(-est_w_in // usable))
            # count explicit newlines inside runs
            nl = txt.count("\x0b") + sum(r.text.count("\n") for r in para.runs)
            lines = max(lines, nl + 1)
            total_h += lines * fs * 1.28 / 72.0 + 0.02
        if total_h > h + 0.12:
            t = tf.paragraphs[0].runs[0].text[:24] if tf.paragraphs and tf.paragraphs[0].runs else "?"
            print(f"[p{idx}] OVERFLOW? est {total_h:.2f}in > box {h:.2f}in  '{t}' fs~{fs}")
            issues += 1
print("issues:", issues)
