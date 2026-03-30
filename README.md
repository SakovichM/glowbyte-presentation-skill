# GlowByte Presentation Skill

Claude Code skill for generating PowerPoint presentations in the GlowByte corporate design system.

## What it does

The `/presentation` command generates a complete `.pptx` file using `python-pptx` with GlowByte branding:

- **Montserrat** typography (Bold / Medium)
- **Color palette**: Orange `#FE6900`, Teal `#337D76`, Dark Blue `#33497D`
- **Branded elements**: logo, chevrons, triangles on every slide
- **Three layout types**: title slide, left-panel with numbered stages, card grid
- **Decorative geometry**: circles, arcs, quarter-circles, dot patterns

## Installation

### Option 1: Add to your project (recommended for teams)

Copy the skill into your project's `.claude/skills/` directory:

```bash
# From your project root
mkdir -p .claude/skills
cp -r path/to/glowbyte-presentation-skill/skills/presentation .claude/skills/presentation
```

Or clone directly:

```bash
git clone https://github.com/SakovichM/glowbyte-presentation-skill.git /tmp/gps
cp -r /tmp/gps/skills/presentation .claude/skills/presentation
```

Commit `.claude/skills/presentation/` to your repo — everyone on the team gets the skill automatically.

### Option 2: Install globally (for personal use across all projects)

```bash
git clone https://github.com/SakovichM/glowbyte-presentation-skill.git /tmp/gps
mkdir -p ~/.claude/skills
cp -r /tmp/gps/skills/presentation ~/.claude/skills/presentation
```

## Prerequisites

Your project must contain the following files for the generated script to work:

| File / Directory | Purpose |
|---|---|
| `design_system.md` | Full design system specification |
| `build_presentation.py` | Reference implementation with helper functions |
| `_template_assets/` | Brand images (logo, chevrons, triangles, icons, etc.) |
| `Шаблон презентации/BurgerKing + GBC + GreenPlum.pptx` | Base PPTX template with themes and master slides |

Python dependency:

```bash
pip install python-pptx
```

## Usage

In Claude Code, run:

```
/presentation <topic or description>
```

### Examples

```
/presentation Обзор архитектуры микросервисов для DevOps
/presentation Квартальный отчет по производительности Greenplum
/presentation Roadmap миграции на Kubernetes — 3 этапа
```

Claude will:
1. Read the design system and reference implementation
2. Generate a Python script tailored to your topic
3. Run the script to produce the `.pptx` file
4. Report the filename and slide count

## Slide Layouts

### Title Slide
Left side: title + subtitle. Right side: decorative circle composition (teal, orange, black outlines) with GlowByte logo.

### Left Panel + Numbered Stages
Teal or dark blue panel on the left with large white text. Right side: numbered items (01, 02...) with orange vertical dividers. Best for process flows, roadmaps, scenario lists.

### Card Grid
White background with orange border. 2x3 or 2x2 grid of cards, each with a section icon, title, and bullet points. Best for feature lists, requirements, KPIs.

## Design System Colors

| Color | HEX | Usage |
|---|---|---|
| Orange Primary | `#FE6900` | Main accent, borders, logo |
| Orange Warm | `#FEAF00` | Secondary accent |
| Teal | `#337D76` | Panels, numbering, structure |
| Dark Blue | `#33497D` | Icons, analytics sections |
| Dark Text | `#3B4047` | Main text color |
| White | `#FFFFFF` | Background, text on dark panels |

## License

MIT
