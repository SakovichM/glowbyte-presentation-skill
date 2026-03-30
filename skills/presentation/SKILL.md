---
name: presentation
description: Generate PowerPoint presentations in GlowByte corporate design system style using python-pptx. Use when the user asks to create a presentation, slides, or PPTX.
disable-model-invocation: true
argument-hint: "[topic or description of the presentation]"
allowed-tools: Read, Write, Edit, Bash, Glob, Grep
---

# GlowByte Presentation Generator

Generate a `.pptx` presentation in the GlowByte corporate design system using `python-pptx`.

## Task

Create a Python script that generates a presentation on the topic: **$ARGUMENTS**

## Mandatory Steps

1. Read the design system: `design_system.md` in the project root
2. Read the reference implementation: `build_presentation.py` in the project root — use the same helper functions and patterns
3. Generate a new Python script (e.g. `build_<topic>.py`) that creates the presentation
4. Run the script to produce the `.pptx` file
5. Report the output filename and slide count

## Design System Constants (Quick Reference)

```python
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

# Colors
ORANGE       = RGBColor(0xFE, 0x69, 0x00)  # Primary accent
ORANGE_WARM  = RGBColor(0xFE, 0xAF, 0x00)  # Secondary accent
TEAL         = RGBColor(0x33, 0x7D, 0x76)   # Panels, structure
DARK_BLUE    = RGBColor(0x33, 0x49, 0x7D)   # Icons, sections
DARK_TEXT     = RGBColor(0x3B, 0x40, 0x47)   # Main text
BLACK        = RGBColor(0x00, 0x00, 0x00)
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG     = RGBColor(0xF5, 0xF5, 0xF5)   # Light card background
MUTED_GRAY   = RGBColor(0x52, 0x6E, 0x7B)

# Fonts
FONT         = "Montserrat"
FONT_MEDIUM  = "Montserrat Medium"

# Font sizes
TITLE_SIZE   = Pt(20)
SUBTITLE_SIZE = Pt(13.7)
BODY_SIZE    = Pt(11.3)
BODY_SM_SIZE = Pt(11)
NUMBER_SIZE  = Pt(24)
SMALL_SIZE   = Pt(9)

# Borders
BORDER_THIN  = 9525    # 0.75pt
BORDER_THICK = 19050   # 1.5pt

# Branding element positions (every content slide)
LOGO_POS  = (8112637, 249613);  LOGO_SIZE = (921150, 571275)
TRI_POS   = (6, 4528670);       TRI_SIZE  = (266700, 622300)
CHEV_POS  = (7662685, 3649662); CHEV_SIZE = (410400, 2380319)

# Title positions
TITLE_X = 789375;  TITLE_Y = 180400
TITLE_W = 5964000; TITLE_H = 500000
SUB_Y   = 718450;  SUB_H   = 387300

ASSETS = "_template_assets"
```

## Template

Always load from: `Шаблон презентации/BurgerKing + GBC + GreenPlum.pptx`
Remove all existing slides, use BLANK layout for new ones.

## Required Helper Functions

Copy these helpers from `build_presentation.py` into the generated script:
- `add_branding(slide)` — logo, triangles, chevrons on every content slide
- `set_font(run, ...)` — configure font on a run
- `add_title(slide, text, subtitle)` — slide title at standard position
- `add_textbox(slide, x, y, w, h, items, ...)` — text block with bullets, supports `(bold, normal)` tuples
- `add_rect(slide, x, y, w, h, ...)` — rectangle with optional fill/border
- `add_circle(slide, x, y, size, fill_color, ...)` — oval shape
- `add_vline(slide, x, y, h, ...)` — vertical orange divider
- `add_number(slide, x, y, num_text, ...)` — large stage numbers (01, 02...)
- `add_section_icon(slide, x, y, variant)` — section icon (orange/blue)

## Available Slide Layouts

### 1. Title Slide
- Left: title text (28pt bold), subtitle, subtext
- Right: decorative circles composition (teal, orange, black outlines)
- Assets: `layout_image12.png` (arcs), `layout_image15.png` (logo), `layout_image17.png` (half-circle), `layout_image20.png` (dot grid)
- See `build_presentation.py` slide 1 for exact positions

### 2. Content Slide with Left Teal/DarkBlue Panel
- Left: colored panel (2724900 EMU wide) with white bold text (22pt) + decorative circles
- Right: numbered items (01, 02...) with orange vertical dividers
- Good for: process flows, staged plans, scenario lists
- See `build_presentation.py` slides 3, 6, 7, 9, 12

### 3. Standard Content Slide with Card Grid
- White background with orange border rectangle
- Title + subtitle at top
- 2x3 or 2x2 grid of cards, each with section icon + title + bullet points
- Good for: feature lists, requirements, KPIs
- See `build_presentation.py` slides 4, 5, 8, 10, 11

## Rules

1. Every content slide (non-title) MUST call `add_branding(slide)`
2. Use only Montserrat / Montserrat Medium fonts
3. Color usage: orange for primary accent/borders, teal for structure/numbers, dark blue for analytics sections
4. Orange border rectangle on card-grid slides: `add_rect(s, 660710, 1100000, 7827300, 3600000, border_color=ORANGE, border_width=BORDER_THIN)`
5. Vertical dividers: orange `#FE6A00`, 1.5pt
6. Text on dark panels: white only
7. All image paths checked with `os.path.exists()` before adding
8. Bullet character: `\u2022` with two spaces
9. Pick layout type per slide based on content — panels for processes/stages, card grids for feature lists
10. Output file named descriptively in Russian transliteration or English
