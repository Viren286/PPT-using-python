# Travel Planning Research: Presentation Generator

`ppt1.py` builds a 19-slide research deck on travel planning with `python-pptx`: personas, interview insights, frustration and gap-analysis charts, a competitive analysis, a proposed service concept and next steps.

## Run it

```bash
pip install -r requirements.txt
python ppt1.py
```

The deck is saved as `travel_planning_research.pptx` next to the script. A pre-built copy is included in the repo.

## Images

The slides use the PNGs in this folder (`travel_hero.png`, `research_interview.png`, `icon_*.png`, …). They're loaded from the script's own folder, so you can run it from anywhere. If an image is missing, the script prints a note, and most slides draw a text or emoji placeholder in its place.

## Editing the content

Each slide is built by its own `slide_*` function (`slide_competitive`, `slide_learnings`, …), and charts are drawn with matplotlib. Change the text or numbers in a function and re-run.
