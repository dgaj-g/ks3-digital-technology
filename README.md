# KS3 Digital Technology — Classroom Resources

A growing collection of interactive resources for Key Stage 3 Digital Technology lessons at St Mary's Grammar School, Magherafelt.

## Topics

| Topic | Year | Format | Lessons |
| --- | --- | --- | --- |
| [App Den — The Big Pitch](App_Den_Project_KS3/) | Year 10 | Group project + pitch deck | 6 × 50 min |

## Live site

The activities are designed to run in any modern web browser — no install needed.

Visit the live deployment: **[https://dgaj-g.github.io/ks3-digital-technology/](https://dgaj-g.github.io/ks3-digital-technology/)**

## How a topic pack is structured

Every topic includes:

- **`index.html`** — the project brief students see in lesson 1
- **`workbook.html`** — printable A4 student workbook
- **`marksheet.html`** — banded teacher mark sheet
- **`teacher_pacing_guide.html`** — private lesson-by-lesson plan
- Any supporting `.pptx` templates students fill in

## Tech

Pure vanilla HTML / CSS / JavaScript — no frameworks, no external dependencies. Each HTML file is self-contained and works offline.

PowerPoint templates are generated from the `build_*.py` scripts using `python-pptx`. To regenerate after editing a script:

```bash
python3 build_pitch_template.py
python3 build_wireframe_template.py
```
