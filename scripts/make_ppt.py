#!/usr/bin/env python3
import os
import argparse
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor

def load_readme(path):
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return f.read().strip()
    return "(no README.md found)"

def apply_theme(prs, bg_color=(255,255,255), title_color=(0,0,0)):
    for slide in prs.slides:
        try:
            bg = slide.background
            fill = bg.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(*bg_color)
        except Exception:
            pass
        # title font color
        for shape in slide.shapes:
            if shape.has_text_frame and shape == slide.shapes.title:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.color.rgb = RGBColor(*title_color)

def add_speaker_notes(slide, notes):
    try:
        notes_slide = slide.notes_slide
    except Exception:
        notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.clear()
    tf.text = notes

def build_ppt(repo_name, owner, readme_path, custom_text=None, bg_color=(255,255,255)):
    content = load_readme(readme_path)
    prs = Presentation()
    # Title slide
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = repo_name
    if len(slide.placeholders) > 1:
        try:
            slide.placeholders[1].text = f"Owner: {owner}"
        except Exception:
            pass
    add_speaker_notes(slide, f"Repository: {repo_name}\nOwner: {owner}")

    # README slides
    paras = [p.strip() for p in content.split('\n\n') if p.strip()]
    if not paras:
        paras = [line.strip() for line in content.splitlines() if line.strip()]
    max_bullets = 8
    for i in range(0, len(paras), max_bullets):
        chunk = paras[i:i+max_bullets]
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = "README"
        body = slide.shapes.placeholders[1].text_frame
        body.text = chunk[0].replace('\n', ' ')
        for para in chunk[1:]:
            p = body.add_paragraph()
            p.text = para.replace('\n', ' ')
            p.level = 0
        add_speaker_notes(slide, "Notes for README slide")

    # Custom slide if provided
    if custom_text:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = "Custom"
        body = slide.shapes.placeholders[1].text_frame
        body.text = custom_text
        add_speaker_notes(slide, f"Custom notes:\n{custom_text}")

    # Apply simple theme (background color)
    apply_theme(prs, bg_color=bg_color)

    out = "presentation.pptx"
    prs.save(out)
    return out

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--title', default='test')
    parser.add_argument('--owner', default='AccenChandra')
    parser.add_argument('--readme', default='README.md')
    parser.add_argument('--custom', default=None, help='Custom slide text')
    parser.add_argument('--bg', default='255,255,255', help='Background RGB, e.g. 240,240,240')
    args = parser.parse_args()
    bg = tuple(int(x) for x in args.bg.split(',')) if args.bg else (255,255,255)
    out = build_ppt(args.title, args.owner, args.readme, custom_text=args.custom, bg_color=bg)
    print(f"Saved {out}")

if __name__ == '__main__':
    main()
