---
name: academic-ppt-generator
description: Generate publication-ready academic presentation PPTX based on the Wuhan University GNSS Center template and Academic Monochrome-Blue visual system. Enforces 3-tier slide hierarchy, >=16pt Microsoft YaHei typography, restrained navy/ice-blue card palette, and 4 signature native-editable layout paradigms (3-stage flow, closed-loop + schema, dual-column method comparison, step-by-step + structured report card). Use whenever the user asks to generate, update, or convert GNSS or research content/figures into PPT/slides, or mentions '做PPT', '汇报幻灯片', '生成PPT', '学术汇报'.
---

# Academic PPT Generation Skill (Wuhan University Template)

## When to Use
Use this skill whenever the user asks to generate, update, or convert research architectures, workflows, experimental results, or figures into presentation slides following the Wuhan University GNSS Center academic report standard.

## Fully Self-Contained Bundle
This skill is 100% portable and self-contained:
- **Bundled Master Template**: [`resources/template.pptx`](./resources/template.pptx) (Wuhan University Layout 6)
- **Reusable Core Engine**: [`scripts/generate_ppt.py`](./scripts/generate_ppt.py)
- **Detailed Visual & Layout Manual**: [`references/whu_gnss_style_guide.md`](./references/whu_gnss_style_guide.md) (read before designing multi-card diagrams or custom layouts)

## Deck Structure (16:9 Widescreen, 13.33" x 7.50")
1. **Cover Slide**: Dual-institution branding (Wuhan University + GNSS Research Center logos), main title, presenter, affiliation, and date (`YYYY.MM`).
2. **Section Divider Slide**: Same dual-institution header, clean whitespace, large Chinese numeral (`一`, `二`, ...) + section title.
3. **Content Slide (Layout 6 "仅标题")**: Preserves master top-left blue overlapping squares, top horizontal blue gradient bar (`#0D5BB3` -> `#D8EAFC`), and top-right WHU emblem.

## Slide Construction Hierarchy (Strictly Invariant)
Every content slide must follow the 3-tier structure:
1. **Title** (`left=901700, top=151524`, ~`x=0.99", y=0.17"`): `微软雅黑` **28pt Bold**, black. Prefer colon-scoped titles (`模块定位：核心主题`).
2. **1-Line Intro** (`y≈0.92"`, full width): `微软雅黑` **18–20pt**, dark gray/black, **strictly 1 single line** stating the core takeaway ("method -> goal"). Prefix `❑ ` by default (may be omitted when matching a stripped-down merged deck style).
3. **Main Visual Canvas** (`y≈1.48"–7.10"`): Eliminate dense bullet walls. Present either aspect-ratio-preserved figures or **100% native editable vector diagrams/cards**.

## Typography, Color & Plainspoken Invariants (严格视觉与去 AI 味底线)
- **Unified Font**: `微软雅黑` across all runs (explicitly set both `<a:latin>` and `<a:ea>`).
- **Minimum Font Size**: **>= 16pt** for all body/card/label text (only dense raw JSON/code blocks may drop to `11–13pt`).
- **Strict 3-Color Text Policy (字体颜色仅限黑/红/白，严禁其他彩色字)**:
  - **Black `#000000`**: All slide titles, intro lines, card headings, body text, and flowchart labels on light backgrounds.
  - **Red `#C00000`**: Sparing bold emphasis on key conclusions, metrics, or core terms only.
  - **White `#FFFFFF`**: Strictly reserved for text inside `#2F5995` blue header bars or badges.
  - **FORBIDDEN**: Never use blue, green, purple, orange, or tinted text runs anywhere on the slide.
- **Plainspoken & Anti-AI-Slop Writing (通俗易懂 · 去 AI 味)**:
  - Write concrete, direct Chinese like a real researcher speaking at a seminar—state **what it contains** and **what it does** plainly.
  - **Ban AI buzzwords & empty padding**: Never use clichés like `赋能`, `抓手`, `闭环落地`, `打通最后一公里`, `秒级快速预警`, `锚定客观指标`, `消除黑盒风险`, `质量跃升`, `多维深度赋能`, `高可信生态`.
  - Prefer direct phrasing: e.g., `列出原始指标，确保结论可追溯` instead of `锚定波形与地理客观指标，确保结论可追溯`; `给出下一步的监测或执法建议` instead of `打通研判到处置最后一公里`.
- **Shape & Connector Palette**:
  - Primary Header Blue `#2F5995` / `RGB(47, 89, 149)` (stage/panel top header banners and numbered badges)
  - Unified Box/Card Border Gray `#C7C7C7` / `RGB(199, 199, 199)` (all content boxes, cards, and flowchart nodes)
  - Flow Lines & Arrowheads `#000000` / `RGB(0, 0, 0)` (pure black orthogonal lines, **`1.5pt`** width, sharp `triangle` arrowhead `w="med", len="med"`; cross-stage connectors use a white `#FFFFFF` + `#C7C7C7`-bordered rounded pill label centered on the line)
  - Card Fill `#FFFFFF` (clean white) or `#FAFBFD` (crisp outer container canvas)

## Signature Content Layout Paradigms (四大高频版式)
> [!IMPORTANT]
> Always prefer structured visual skeletons over 2×2 text grids. Choose the paradigm matching the slide's narrative (see [`references/whu_gnss_style_guide.md`](./references/whu_gnss_style_guide.md) for exact geometry and patterns):
> 1. **3-Stage Horizontal End-to-End Pipeline**: 3 equal-width white containers with `#2F5995` (`RGB(47, 89, 149)`) top banners + internal vertical flow + labeled horizontal transition arrows (`阶段一/二/三`).
> 2. **Closed-Loop Pipeline + Schema Composite**: Combine data/processing loop (inputs -> generation -> human verification -> output) with a compact structured format card (e.g., Alpaca JSON 3-field summary) on one slide.
> 3. **Dual-Column Method Comparison + Bottom Takeaway**: Left vs. Right symmetric stages bridged by an intermediate artifact arrow; each column follows `Input -> Visual Mechanism -> Output -> ▪ 原理 / ▪ 效果` 4-tier rhythm.
> 4. **Left Stepwise Reasoning + Right Structured Result Card**: Left ~40% numbered cards (`01`/`02`/`03`) + center transition arrow -> Right ~55% 4-in-1 report showcase (dark summary header + red-accented conclusion/confidence + horizontal CoT bars + bottom evidence tags & warm-yellow action card).
> 5. **Topology-First Split** (for algorithm/system figures): Left 60% topology diagram + Right 40% analysis cards, or Top 65% diagram + Bottom 35% dual cards.

## Implementation & Verification Standard
- Use `python-pptx` directly (reference [`scripts/generate_ppt.py`](./scripts/generate_ppt.py)); prefer 100% native editable AutoShapes/TextBoxes/Connectors over pasted text bitmaps.
- Never invoke PowerPoint COM automation in background execution to prevent GUI dialog hangs.
- When generating more slides than the template default, reformat existing slides first before adding new ones to prevent part-name duplication collisions.
- **Post-generation Verification Gate**: Verify programmatically that (a) every text run uses `微软雅黑` on both `a:latin` and `a:ea`, (b) all non-code runs satisfy `size >= 16pt`, (c) **every text run color is strictly in `{'000000', 'C00000', 'FFFFFF'}`**, (d) all non-header box borders are `#C7C7C7`, (e) the 1-line intro does not wrap, and (f) all shapes stay within safe slide margins (`0.42"–12.91"` × `0.15"–7.25"`).
