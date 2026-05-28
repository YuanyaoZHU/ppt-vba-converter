# PPT VBA Converter

A Claude Code skill for converting HTML/CSS static slides to editable PowerPoint VBA macros.

## Purpose

When working with presentation projects that have HTML/CSS source designs but need editable PowerPoint output, this skill provides a standardized workflow to generate `.bas` VBA macro files that recreate the slides programmatically in PowerPoint.

## Key Features

- **Exact color mapping**: CSS variables → precise VBA RGB values
- **Font size scaling**: CSS px → enlarged PPT pt sizes (adapted for 16:9 templates)
- **Layout pattern templates**: Head-bars, cards, gradient blocks, image placeholders, pill badges
- **Pitfall prevention**: Rules to avoid common VBA compilation errors (case-insensitive conflicts, unsupported properties, etc.)
- **Self-check checklist**: Verify output before delivery

## Canvas Specs

- PowerPoint 16:9 canvas: **960 × 540 points**
- Content safe zone: **y=55** to **y=485**
- Head-bar standard: y=55, height=48px

## Usage

1. Place this skill file in `~/.claude/skills/`
2. In Claude Code, invoke with `/ppt-vba-converter` or mention "PPT VBA conversion"
3. Provide the HTML source file and target slide numbers
4. Copy the generated `.bas` files into PowerPoint VBA editor (Alt+F11)

## Author

Created for [熠星创新创业大赛路演PPT](https://github.com/YuanyaoZHU) project.
