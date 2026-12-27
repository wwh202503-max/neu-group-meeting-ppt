---
name: neu-group-meeting-ppt
description: >-
  Create, continue, or restyle Northeastern University (东北大学) academic group-meeting
  PowerPoint presentations (.pptx) using a unified card-based layout, pure-black typography
  with bold emphasis, native editable PowerPoint OMML equations, and high-resolution paper
  figure crops. Use when the user asks to make a 组会PPT, academic report slide deck,
  paper-reading presentation, continue an existing NEU-style PPT, or unify slides to the
  NEU group-meeting master template.
---

# Northeastern University Group-Meeting PPT Skill

Build clean, cohesive 16:9 (`13.33" × 7.50"`) academic group-meeting decks modeled on the
Northeastern University (`过渡页`) master template.

## Included Assets

- **Master template**: [neu_group_meeting_template.pptx](./resources/neu_group_meeting_template.pptx)
  - Slide 1: Cover page (NEU arched blue banner + white logo + EN/CN title + presenter/date)
  - Slide 2: Blank content base (`过渡页` background + NEU top-right logo + top-left blue pill)
  - Slide 3: Left visual + right derivation/text card
  - Slide 4: Two-column comparison cards
  - Slide 5: Top summary table + bottom 2 charts + conclusion card
- **Python drawing helpers**: [ppt_helpers.py](./scripts/ppt_helpers.py)
- **LaTeX → OMML converter**: [latex_to_omml.py](./scripts/latex_to_omml.py)
- **Full style & layout specification**: [layout_specs.md](./references/layout_specs.md)

## Core Design Tokens (Always Enforce)

| Token | Value | Usage |
| :--- | :--- | :--- |
| Canvas | `13.333" × 7.500"` (16:9) | Safe content area: `x=0.32–13.00"`, `y=1.24–7.10"` |
| Slide layout | `prs.slide_layouts[1]` (`过渡页`) | Light diagonal-hatched background + top-right NEU logo |
| Primary Blue | `#034C9C` | Title pill fill, `0.065"` vertical accent bars, and optional highlight borders (**do NOT use blue for table fills**) |
| Card Fill (Text) | **None (default)** | **Place explanatory text & derivations directly on the slide canvas** using whitespace, `#034C9C` left accent bars, and thin `#CBD5E1` dividers — do **NOT** wrap ordinary text in boxes |
| Card Fill (Visual) | `#FFFFFF` (optional) | Only wrap diagrams/curves when needed for crisp edge contrast against the hatched background |
| Highlight Fill | `#E8F0FA` (sparingly) | **At most 1 per slide** — reserved strictly for the final key equation or core takeaway |
| Tables (三线表) | **Monochrome B&W only** | **Academic thesis three-line style**: `#000000` top/bottom (`1.5 pt`) & header (`0.75 pt`) rules, no vertical borders, white background (optional faint `#F5F5F5` highlight/zebra), **NO blue fills**. Highlight best values in **bold black**. Complex tables may be rendered as crisp 300 DPI PNGs and inserted. |
| Card Border | `#B8C9DE` (`0.75–1.0 pt`) | Use lightly; **never nest a bordered box inside another bordered box** |
| **Text Color Rule** | **`#000000` (pure black)** | **All body text, subtitles, eq tags, captions, and table cells MUST be pure black. Emphasis/headings/key values MUST be black + bold (never colored text).** |
| Inverse Text | `#FFFFFF` | **Only** inside `#034C9C` title pills (never use white-on-blue table headers) |
| Title Pill | `x=0.20, y=0.27, h=0.80"` | Rounded rect, `27 pt` white text (`黑体` EA + `Times New Roman` Latin) |
| Subtitle / Section Headings | Right of pill (`x < 11.70"`) & accent-bar headings | **`黑体` (EA)** + `Times New Roman` (Latin), `13–15.5 pt`, `#000000` (headings bold) |
| Body / Equations | `12–15 pt` / `Cambria Math` | **Body: `华文宋体` (EA)** + `Times New Roman` (Latin), `#000000`; **Equations**: native OMML `<a14:m>` (`Cambria Math`) |

## Workflow

### 1. Plan Slide Structure
Pick the fewest slides needed (typically 1 slide = 1 clear takeaway) and choose one archetype from [layout_specs.md](./references/layout_specs.md):
- **Cover**: Update EN title, CN title, and `汇报人 | 日期` on Slide 1.
- **Derivation / Mechanism**: *Left Visual + Right Derivation* (or *Row-by-Row Derivation* when no diagram). Put final result in an `#E8F0FA` highlight box.
- **Algorithm / Comparison**: *Two-Column Cards* (left/right equal width `6.18"`).
- **Bottom-Heavy Equations**: *Top 2-Column + Bottom Full-Width Highlight Card* (great for coupled ODEs / coefficient lists).
- **Experiment Results**: *Top Three-Line Table + Bottom 2 Representative Curves + Conclusion Card*.

### 2. Extract Figures from Source PDF (if applicable)
- Render figure regions with `fitz` (PyMuPDF) at **300 DPI** and auto-trim outer white margins with Pillow (`pad=16 px`).
- Embed via `add_picture_fit(...)` so aspect ratio is never distorted.

### 3. Convert Equations to Native Editable OMML
- Write a JSON map `{"eq_1": "latex...", ...}` (use raw strings `String.raw` in JS / `r"..."` in Python so `\t`, `\r`, `\b` are never escaped).
- Run [latex_to_omml.py](./scripts/latex_to_omml.py) to convert LaTeX → MathML (via local KaTeX) → Office OMML (via `C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL`).
- Embed each equation with `add_omml(...)` in [ppt_helpers.py](./scripts/ppt_helpers.py) (uses `<mc:AlternateContent><mc:Choice Requires="a14"><p:sp>...<a14:m><m:oMathPara>...</m:oMathPara></a14:m>...</p:sp></mc:Choice></mc:AlternateContent>` with `Cambria Math` black `<a:rPr>`).
- **When restyling existing slides**: preserve every original `<mc:AlternateContent>` and `<p:pic>` XML verbatim—only update `<a:xfrm>` position/size (and drop stale `<mc:Fallback>`). Never alter existing text or math strings without user permission.

### 4. Build or Continue the Deck
- **New deck**: Load `resources/neu_group_meeting_template.pptx`, remove unused starter slides (or delete via PowerPoint COM after cloning Slide 1), add new slides with `prs.slide_layouts[1]`.
- **Continue existing deck**: Load the user's `.pptx`, append new slides with `prs.slide_layouts[1]`, then call `insert_new_slides_after(prs, orig_count, after_1based_index)` to move them right after the target slide. **Always save to a new filename** (never overwrite the user's original file).
- **Numeric version naming + change summary**: Name every updated PPT as `<base>_v<N>_<本次改动简述>.pptx` (e.g. `wwh12.21_v4_调整第10页公式.pptx`), where `N` increments by 1 from the highest existing `_v<N>_` version in the output directory (`N = max + 1`). Keep `<本次改动简述>` short (3–10 Chinese chars, no illegal filename chars).
- **Version retention (keep latest 3)**: In the output directory, after saving a new generated version of a deck, keep only the **latest 3** generated `.pptx` versions for that deck (sorted by version number / `LastWriteTime` descending) and delete older ones—never delete the user's original source file or the master template (`东北大学组会PPT母版.pptx`). If an older file is locked/open in PowerPoint, skip it and inform the user.

### 5. Visual & Integrity Verification (Mandatory)
1. **Export via PowerPoint COM** (proves zero XML corruption and accurate OMML rendering):
   ```powershell
   $ppt = New-Object -ComObject PowerPoint.Application
   $pres = $ppt.Presentations.Open("<abs_out.pptx>", -1, 0, 0)
   foreach ($i in @(1, 2, 3)) { $pres.Slides.Item($i).Export("<dir>\s_$i.png", "PNG", 1600, 900) }
   $pres.Close()
   ```
   *(Do **not** call `$ppt.Quit()` if the user may already have another presentation open.)*
2. **Inspect every exported PNG** with `read_file` and check:
   - Zero overlapping text, equations, or borders (especially tall `\sqrt{\sum}` and `\sum` tops).
   - No 1-character orphan wraps near card bottoms or subtitles.
   - All non-header text is pure black (`#000000`), with emphasis in bold.
   - **Font families explicitly set on every run** (do not rely on theme fallback): headers/subtitles/section headings/table headers use `a:ea="黑体"`; all body text/captions/notes/table cells use `a:ea="华文宋体"`; **all English text & numbers use `a:latin="Times New Roman"`** (`a:cs="Times New Roman"`).
   - Top-right NEU logo is never overlapped by subtitles.
   - **No over-boxing**: ordinary explanatory text sits directly on the canvas (no outer rectangle around every text block, and **zero nested bordered boxes**).
   - **No awkward "引出下文" teaser boxes**: present the motivation for an improvement directly on the slide where the improvement is introduced, rather than placing a forward-teaser box at the bottom of the preceding slide.
3. **If restyling existing slides**: run an automated XML diff verifying every `<a:t>`, `<m:t>`, and `<p:pic>` count matches 100% before and after.
