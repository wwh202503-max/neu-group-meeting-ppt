# NEU Group-Meeting PPT — Layout & Style Specification

## 1. Cover Page (`Slide 1`)
- **Canvas**: `13.333" × 7.500"` (16:9), layout `过渡页` (subtle light diagonal hatch background).
- **Top Banner**: Arched deep-blue (`#034C9C`) banner spanning `y = 0 ~ 3.90"` with a white double-arc bottom trim and centered white Northeastern University logo (`x=3.97, y=0.86, w=5.40, h=1.85"`).
- **English Title (`text-2`)**: `x=0.34, y=4.15, w=12.85, h=0.97"`, `30 pt` `Times New Roman`, `#202C3A`, centered.
- **Chinese Title (`text-1`)**: `x=0.99, y=5.38, w=11.46, h=1.09"`, `36 pt`, `#034C9C`, centered.
- **Presenter / Date Line**: `x=2.00, y=6.48, w=9.33, h=0.45"`, `15 pt`, `#4A5568`, centered (`汇报人：姓名 | 日期：YYYY.MM.DD`).

## 2. Content Page Chrome (All Slides ≥ 2)
- **Layout**: `prs.slide_layouts[1]` (`过渡页`), automatically providing the light hatched background and top-right NEU logo (`x ≈ 11.4–13.2", y ≈ 0.1–0.9"`).
- **Title Pill**: Top-left `roundRect` at `x=0.20, y=0.27, h=0.80"`, fill `#034C9C`, no border.
  - Auto-width formula: `max(2.05, n_cn * 0.42 + n_en * 0.25 + 0.55)` inches.
  - Text: `27 pt` `#FFFFFF`, centered, `黑体` (EA) + `Times New Roman` (Latin).
- **Subtitle (optional)**: Starts at `x = 0.20 + pill_w + 0.24"`, ends at `x ≤ 11.70"` (clear of NEU logo), `y=0.36, h=0.62"`, `13.2–14 pt` `#000000`, single line.
- **Safe Content Area**: `x = 0.32 ~ 13.00"` (`w = 12.68"`), `y = 1.24 ~ 7.10"` (`h = 5.86"`).

## 3. Box-Restraint & Typography Grammar
- **Default: NO box around ordinary text.** Place explanations, bullet lists, and formula derivations directly on the slide canvas. Establish hierarchy with generous whitespace, column alignment, `#034C9C` left vertical accent bars (`0.065" × 0.24"`), and thin `#CBD5E1` horizontal/vertical hairline dividers (`0.012"`).
- **Never nest a bordered box inside another bordered box.**
- **When to use a container (sparingly, roundRect `adj = 2800`)**:
  1. *Highlight Box* (max 1 per slide, optional): `#E8F0FA` fill with a thin `#034C9C` border (or left accent bar only) — strictly for a single final equation, limitation summary, or core takeaway.
  2. *Visual Backing* (optional): `#FFFFFF` fill (borderless or `#B8C9DE` `0.75 pt`) — only when a figure has uneven white margins and needs clean framing against the hatched background.
- **Section Accent Bar**: `0.065" × 0.24"` solid `#034C9C` rectangle placed `0.13"` left of each section heading.
- **Font Family Rule (Content Slides)**:
  - **Title Pill, Header Subtitle & Section Headings (页头小标题 / 小节标题)**: **`黑体`** (East Asian) + `Times New Roman` (Latin).
  - **Body Text, Notes, Captions, Table Cells (正文)**: **`华文宋体`** (East Asian) + `Times New Roman` (Latin).
  - **Equations**: `Cambria Math` (native OMML).
- **Black-Text Rule**:
  - Body text, subtitles, equation tags, image captions, and table cells: **`#000000`**.
  - Section headings, inline emphasis, and highlighted table values: **`#000000` + Bold**.
  - Only `#034C9C` title pills and `#034C9C` table headers use `#FFFFFF` text.
- **Equations**: Native OMML (`Cambria Math`, `13–17 pt`, `#000000`), centered in their column with optional right-aligned `(x.y)` tag (`10.5–11.5 pt`).
- **Tables (论文三线表，黑白配色)**: Strict monochrome academic style — **NO blue fill or blue highlight**. `#000000` outer top/bottom rules (`1.5 pt`), `#000000` header bottom rule (`0.75 pt`), optional faint `#E0E0E0` (`0.4 pt`) row hairlines, zero vertical borders, pure white `#FFFFFF` background (at most very faint `#F5F5F5` grayscale highlight on the proposed method column/row), black text with **bold black** emphasis. For dense benchmark tables, render as a crisp 300 DPI PNG (via headless Chrome HTML/CSS) and embed with `add_picture_fit`.

## 4. Five Standard Layout Archetypes
1. **Row-by-Row Derivation** *(e.g. Milling system)*:
   - Single wide `#F2F4F8` card (`x=0.62, y=1.24, w=12.08, h=4.46"`), horizontal `#CBD5E1` dividers (`h=0.012"`), left text (`w=6.20"`) + right OMML equation (`w=4.95"`).
   - Bottom `#E8F0FA` highlight card (`y=5.88, h=1.20"`) for final equation.
2. **Left Visual + Right Derivation** *(e.g. Boiler heated section, Basic DE)*:
   - Left `#FFFFFF` card (`x=0.32, y=1.24, w=3.85–5.96", h=5.86"`).
   - Right `#F2F4F8` card (`w=6.48–8.58", h=5.86"`) with inner/bottom `#E8F0FA` highlight box.
3. **Two-Column Comparison** *(e.g. IDE diversity & adaptive parameters)*:
   - Two equal `#F2F4F8` cards at `x=0.32` and `x=6.82` (`w=6.18", h=5.86"`, gap `0.32"`), each ending with an `#E8F0FA` takeaway box.
4. **Top Split + Bottom Full-Width Highlight** *(e.g. Boiler lumped ODEs)*:
   - Top row (`y=1.24, h=3.80"`): left `#FFFFFF` card (`w=5.72"`) + right `#F2F4F8` card (`w=6.72"`).
   - Bottom row (`y=5.20, h=1.90"`): full-width `#E8F0FA` card (`w=12.68"`) for coupled equations + coefficient list.
5. **Top Table + Bottom Curves + Conclusion** *(e.g. Benchmark results)*:
   - Top table (`x=0.32, y=1.22, w=12.68, h=2.4–2.96"`).
   - Bottom row (`y=4.34, h=2.78"`): two `#FFFFFF` chart cards (`w=4.22"` each) + right `#F2F4F8` conclusion card (`w=3.84"`, `#034C9C` border).
