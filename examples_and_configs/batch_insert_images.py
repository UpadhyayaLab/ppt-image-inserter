#!/usr/bin/env python
"""
Example: Batch Insert Images into PowerPoint

This script demonstrates how to use a YAML config file to batch-insert
images into a PowerPoint presentation.

Usage:
    python batch_insert_images.py configs/example_config.yaml

Requirements:
    - PowerPoint file with title slide (slide 1) and template slide (slide 2)
    - Template slide should have placeholder image(s) at the desired position(s)
    - All images listed in the config file should exist
"""

import copy
import sys
import os
import yaml
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pathlib import Path


def safe_exists(path):
    """Check file existence, using extended-length path prefix on Windows to bypass MAX_PATH (260 chars)."""
    if sys.platform == "win32" and len(path) > 240:
        return os.path.exists(safe_path(path))   # handles UNC and relative paths
    return os.path.exists(path)

# Add parent directory to path to import ppt_image_inserter
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from ppt_image_inserter import lint_presentation, load_approved, deck_strings, unapproved, delete_slides, copy_slide_replace_image, copy_slide_replace_images, backup_presentation, get_all_image_positions, add_label_to_existing_slide, safe_path


def validate_slide_index(slide_index, field_name):
    """Validate a slide index value from the config."""
    if not isinstance(slide_index, int):
        print(f"[ERROR] {field_name} must be an integer (0-based index)")
        print(f"Found: {slide_index} ({type(slide_index).__name__})")
        sys.exit(1)

    if slide_index < 0:
        print(f"[ERROR] {field_name} must be non-negative (found: {slide_index})")
        sys.exit(1)


def normalize_preserve_slides(preserve_slides):
    """Validate preserve_slides and return it as a set."""
    if not isinstance(preserve_slides, list):
        print(f"[ERROR] preserve_slides must be a list of slide indices")
        print(f"Found: {preserve_slides} ({type(preserve_slides).__name__})")
        sys.exit(1)

    normalized = set()
    for slide_index in preserve_slides:
        validate_slide_index(slide_index, "preserve_slides entry")
        normalized.add(slide_index)

    return normalized


def get_image_spec_template_slide(image_spec, default_template_slide):
    """Return the original template slide index for an image spec (any dict entry may
    override it; a legacy {path:, template_slide:} entry used to be filled from the
    default template with its own template_slide ignored, bug hunt 2026-10-26)."""
    if isinstance(image_spec, dict):
        return image_spec.get('template_slide', default_template_slide)
    return default_template_slide


def get_manual_position(config):
    """The config's manual `position` (inches) when `auto_position: false`, else None.

    Both keys are documented in CLAUDE.md, but the script never read them: a config with
    `auto_position: false` was silently auto-positioned (bug hunt 2026-10-26). Applies to
    single-image entries; multi-image slides always take their template's positions.
    """
    if config.get('auto_position', True) is not False:
        if 'position' in config:
            print("[WARNING] 'position' is ignored unless 'auto_position: false' is set")
        return None
    pos = config.get('position')
    keys = ('left', 'top', 'width', 'height')
    if not isinstance(pos, dict) or not all(isinstance(pos.get(k), (int, float)) for k in keys):
        print(f"[ERROR] auto_position is false, so 'position' must give numeric {', '.join(keys)} "
              f"(inches); found: {pos}")
        sys.exit(1)
    print(f"Manual position for single-image slides: {pos}")
    return {k: float(pos[k]) for k in keys}


def collect_template_slide_indices(images, default_template_slide):
    """Collect all original template slide indices needed by the config."""
    template_slide_indices = {default_template_slide}

    for image_number, image_spec in enumerate(images, start=1):
        template_slide = get_image_spec_template_slide(image_spec, default_template_slide)
        validate_slide_index(template_slide, f"images[{image_number}].template_slide")
        template_slide_indices.add(template_slide)

    return template_slide_indices


def build_slide_index_remap(total_slides, preserve_slides):
    """Map original slide indices to their indices after non-preserved slides are deleted."""
    preserved_existing_slides = [
        idx for idx in range(total_slides)
        if idx in preserve_slides
    ]
    return {
        original_index: new_index
        for new_index, original_index in enumerate(preserved_existing_slides)
    }


def validate_config(config, config_path):
    """
    Validate configuration file has all required fields with valid values.

    Args:
        config (dict): Parsed configuration dictionary
        config_path (str): Path to config file (for error messages)

    Raises:
        SystemExit: If validation fails, exits with code 1
    """
    required_fields = ['presentation', 'template_slide', 'images']

    # Check required fields exist
    for field in required_fields:
        if field not in config:
            print(f"[ERROR] Required field '{field}' missing in {config_path}")
            print(f"Config must include: {', '.join(required_fields)}")
            sys.exit(1)

    validate_slide_index(config['template_slide'], 'template_slide')

    # remove_template_slide deletes the template from the file being built. In place that file
    # is the deck the next run starts from, so template_slide would then point at a built slide
    # and every new slide would silently inherit its title (bug hunt 2026-10-31).
    if config.get('remove_template_slide') and not config.get('output_path'):
        print("[ERROR] remove_template_slide needs output_path, so the template file is kept")
        sys.exit(1)

    # Validate images is a list
    if not isinstance(config['images'], list):
        print(f"[ERROR] 'images' must be a list")
        sys.exit(1)

    # Validate images list is not empty
    if len(config['images']) == 0:
        print(f"[ERROR] 'images' list is empty - nothing to process")
        sys.exit(1)

    # Validate presentation file exists
    if not os.path.exists(config['presentation']):
        print(f"[ERROR] Presentation file not found: {config['presentation']}")
        sys.exit(1)

    # Validate presentation is .pptx format
    if not config['presentation'].endswith('.pptx'):
        print(f"[ERROR] Presentation must be .pptx format (not .ppt)")
        print(f"Found: {config['presentation']}")
        sys.exit(1)

    # Validate base_dir exists if specified
    if 'base_dir' in config and config['base_dir']:
        if not os.path.isdir(config['base_dir']):
            print(f"[ERROR] base_dir is not a valid directory: {config['base_dir']}")
            sys.exit(1)

    # Validate output_path if specified
    if 'output_path' in config and config['output_path']:
        # Check output directory exists
        output_dir = os.path.dirname(config['output_path'])
        if output_dir and not os.path.exists(output_dir):
            print(f"[ERROR] Output directory does not exist: {output_dir}")
            sys.exit(1)

        # Validate output_path is .pptx format
        if not config['output_path'].endswith('.pptx'):
            print(f"[ERROR] output_path must be .pptx format")
            print(f"Found: {config['output_path']}")
            sys.exit(1)


def set_title_slide_text(ppt_file, text, size_pt=None):
    """Replace the first slide's title, keeping its formatting (config: title_slide_text).

    size_pt (config: title_slide_size) sets the title's font size in pt; None keeps the template's size.

    A newline in text becomes a line break inside the title, in the first run's formatting. A line written as
    *text* is set as a secondary line: italic, not bold, 24 pt (FF 2026-11-19: "italics, smaller font for
    experiments performed by").
    """
    prs = Presentation(ppt_file)
    paragraph = prs.slides[0].shapes.title.text_frame.paragraphs[0]
    first, *more = text.split('\n')
    run = paragraph.runs[0]._r
    paragraph.runs[0].text = first
    if size_pt:
        run.get_or_add_rPr().set('sz', str(int(round(size_pt * 100))))
    for extra in list(paragraph._p):
        if extra is not run and extra.tag.rsplit('}', 1)[-1] in ('r', 'br', 'fld'):
            paragraph._p.remove(extra)
    anchor = run
    for line in more:
        secondary = len(line) > 2 and line.startswith('*') and line.endswith('*')
        br = paragraph._p.makeelement(qn('a:br'), {})
        if run.rPr is not None:
            br.append(copy.deepcopy(run.rPr))
        new_run = copy.deepcopy(run)
        new_run.t.text = line[1:-1] if secondary else line
        if secondary:
            rpr = new_run.get_or_add_rPr()
            rpr.set('b', '0')
            rpr.set('i', '1')
            rpr.set('sz', '2400')
        anchor.addnext(br)
        br.addnext(new_run)
        anchor = new_run
    prs.save(ppt_file)
    print(f"Title slide: {text}")


def add_corner_note(ppt_file, text, size_pt=16, top_in=0.75, margin_in=0.15, skip=(), overrides=None,
                    at_bottom=False, italic=False):
    """One short bold Calibri line at the upper right of every slide but the title slide (config: corner_note,
    corner_note_size, corner_note_top; FF 2026-11-24: "it should be in upper right hand of each slide. just a brief
    note"). Right-aligned, margin_in from the right edge, its top top_in below the slide top: under the title's
    letters and above the panels on the naive PCA trajectory deck. Check the exported slides that it touches nothing.
    skip: 0-based slide indices left without the note (an images entry with corner_note: false; FF 2026-12-05:
    drop the note on the pooled PCA slide). overrides: {0-based slide index: text} shown there instead of text (an
    images entry with corner_note: "..."; FF 2026-12-05: "To the ight say: \"One point per experiment\"").
    A "\n" in the text starts a second line under the first, same size (FF 2026-12-05, relayed: fit note "yes").
    at_bottom (config corner_note_position: bottom; corner_note_italic): the note goes to the slide bottom instead,
    left-aligned across the slide, anchored to its bottom edge so a long line wraps upward (FF 2026-12-05, relayed:
    "top right text should come at bottom in italics and be a bit larger"). It is named "Bottom text" so text_clear
    keeps the data above it, and a bottom_text already on the slide is moved up to sit just above it."""
    from pptx.enum.text import MSO_ANCHOR
    prs = Presentation(ppt_file)
    w_in, h_in = prs.slide_width.inches, prs.slide_height.inches
    width_in = w_in - 2 * margin_in if at_bottom else w_in / 2
    added = 0
    for i, slide in enumerate(prs.slides):
        if i == 0 or i in skip:
            continue
        added += 1
        note = (overrides or {}).get(i, text)
        height_in = size_pt / 72 * 1.5 * (note.count("\n") + 1)
        if at_bottom:
            top = h_in - margin_in - height_in
            for other in [s for s in slide.shapes if s.name == "Bottom text"]:   # stack the takeaway above the note
                other.top = Inches(top - other.height.inches - 4 / 72)
            box = slide.shapes.add_textbox(Inches(margin_in), Inches(top), Inches(width_in), Inches(height_in))
            box.name = "Bottom text"
        else:
            box = slide.shapes.add_textbox(Inches(w_in - margin_in - width_in), Inches(top_in),
                                           Inches(width_in), Inches(height_in))
            box.name = "Corner note"
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        if at_bottom:
            tf.vertical_anchor = MSO_ANCHOR.BOTTOM
        tf.text = note
        for para in tf.paragraphs:
            para.alignment = PP_ALIGN.LEFT if at_bottom else PP_ALIGN.RIGHT
            para.font.size = Pt(size_pt)
            para.font.bold = True
            para.font.italic = italic
            para.font.name = "Calibri"
    prs.save(ppt_file)
    print(f"Corner note on {added} slide(s): {text}" + (f"; {len(overrides)} with their own note" if overrides else ""))


def add_side_text(slide, lines, slide_w, slide_h, size_pt=18, gap_in=0.2, margin_in=0.15):
    """One bulleted text box (shape "Side text") in the column right of the slide's pictures (images entry
    side_text: [...], side_text_size; FF 2026-12-05: "move text to right. plots go left pls. notes/explanation in one
    bullet section on right in larger text"). The box starts gap_in right of the pictures' right edge and at their top,
    and runs to margin_in from the slide's right and bottom edges; one bulleted paragraph per line, top-anchored,
    wrapping inside the column. text_clear checks its letters against the data like the other texts.
    A line may instead be {equation: {lhs, num, den}}: a typeset PowerPoint equation "lhs = num / den" with num stacked
    over den, same size (FF 2026-12-05: "also: it should use actual equation"). An equation does not wrap, so measure
    in PowerPoint that it fits the column. Google Slides drops math objects (FF 2026-12-05: "somehow equation is not
    appearing in google slides"), so a line {fraction: {lhs, num, den}} draws the same stacked fraction in plain text:
    "lhs =" as the bulleted line, then num underlined (the fraction bar) over den, both centered in the column.
    A line {text, bullet, bold, color, size} sets its own bullet character (e.g. ● / ○ matching a plot's markers), pt size, bold
    (FF 2026-12-05: key points stand out "we need to use bold to do this") and/or a hex color for its text and bullet,
    e.g. a legend keyed to the plot's colors (FF 2026-12-05 on uncolored legend text: "terrible. we have done this
    many times before")."""
    from pptx.enum.text import MSO_ANCHOR
    from ppt_image_inserter.equation import add_fraction
    pics = [s for s in slide.shapes if s.shape_type == 13]
    sw, sh = slide_w, slide_h
    left = max(p.left + p.width for p in pics) + Inches(gap_in)
    top = min(p.top for p in pics)
    box = slide.shapes.add_textbox(left, top, sw - Inches(margin_in) - left, sh - Inches(margin_in) - top)
    box.name = "Side text"
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    indent = int(Pt(size_pt) * 0.9)
    def plain_run(para, text, underline=False, bold=False, color=None, size=None):
        run = para.add_run()
        run.text = text
        run.font.size = Pt(size or size_pt)
        run.font.name = "Calibri"
        run.font.underline = underline
        run.font.bold = bold or None
        if color:
            run.font.color.rgb = RGBColor.from_string(color)
    for k, line in enumerate(lines):
        para = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        fraction = line.get('fraction') if isinstance(line, dict) else None
        if fraction:
            plain_run(para, f"{fraction['lhs']} =")
        elif isinstance(line, dict) and 'text' in line:   # {text, bullet, bold, size}: own bullet, bold and/or pt size
            plain_run(para, line['text'], bold=line.get('bold', False), color=line.get('color'), size=line.get('size'))
        elif isinstance(line, dict):
            eq = line['equation']
            add_fraction(para, eq['lhs'], eq['num'], eq['den'], size_pt)
        else:
            plain_run(para, line)
        para.space_after = Pt(size_pt * (0.15 if fraction else 0.5))
        ppr = para._p.get_or_add_pPr()
        ppr.set('marL', str(indent))
        ppr.set('indent', str(-indent))
        char = line.get('bullet', '•') if isinstance(line, dict) else '•'   # e.g. ● / ○ matching a plot's markers
        bu = ppr.makeelement(qn('a:buChar'), {'char': char})   # bullet; must precede tabLst / defRPr
        later = [c for c in ppr if c.tag in (qn('a:tabLst'), qn('a:defRPr'), qn('a:extLst'))]
        later[0].addprevious(bu) if later else ppr.append(bu)
        color = line.get('color') if isinstance(line, dict) else None
        if color:   # bullet in the line's color (a:buClr must precede a:buChar)
            buclr = ppr.makeelement(qn('a:buClr'), {})
            buclr.append(buclr.makeelement(qn('a:srgbClr'), {'val': color.upper()}))
            bu.addprevious(buclr)
        if fraction:   # numerator underlined as the fraction bar, denominator under it; both centered, unbulleted
            for text, bar, after in ((fraction['num'], True, 0), (fraction['den'], False, 0.5)):
                p2 = tf.add_paragraph()
                plain_run(p2, text, underline=bar)
                p2.alignment = PP_ALIGN.CENTER
                p2.space_after = Pt(size_pt * after)
                p2._p.get_or_add_pPr().set('marL', str(indent))
    return box


def add_caption(slide, text, slide_h, size_pt=16, gap_in=0.05, margin_in=0.1):
    """One regular-weight caption (shape "Caption") directly under the slide's pictures, as wide as they are (images
    entry caption: "...", caption_size, caption_gap; FF 2026-12-09: "explain exact metric ... it needs to be on
    slide"). The box starts gap_in below the pictures' bottom edge (negative: over a PNG's blank bottom margin) and
    runs to margin_in from the slide's bottom; the text wraps inside it, top-anchored. text_clear checks its letters
    against the data like the other texts."""
    from pptx.enum.text import MSO_ANCHOR
    pics = [s for s in slide.shapes if s.shape_type == 13]
    left = min(p.left for p in pics)
    right = max(p.left + p.width for p in pics)
    top = max(p.top + p.height for p in pics) + Inches(gap_in)
    box = slide.shapes.add_textbox(left, top, right - left, slide_h - Inches(margin_in) - top)
    box.name = "Caption"
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    run = tf.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(size_pt)
    run.font.name = "Calibri"
    return box


def main(config_path):
    """Process images according to config file."""

    # Load configuration
    with open(config_path, 'r', encoding='utf-8') as f:
        config = yaml.safe_load(f)

    # Validate configuration
    validate_config(config, config_path)

    ppt_file = config['presentation']
    base_dir = config.get('base_dir', '')
    images = config['images']
    template_slide_index = config.get('template_slide', 1)
    original_template_slide_index = template_slide_index
    add_label = config.get('add_label', True)
    label_side = config.get('label_side', 'right')
    # Crop each image's white margin so plots fill their box (default off)
    trim_whitespace = bool(config.get('trim_whitespace', False))
    title_fit = bool(config.get('title_fit', False))
    # Fixed title font size in pt; titles wrap to more lines (FF 2026-11-19: "titles should not be 1 line")
    title_size = config.get('title_size')
    title_size = int(title_size) if title_size else None
    # bottom_text line style (per-entry bottom_text: "..."), e.g. FF 2026-11-20: "date line should be italics. 18 pt",
    # "bottom left, small margin"; unset keys use workflow.BOTTOM_TEXT_STYLE
    bottom_text_style = {"size": config.get('bottom_text_size'), "italic": config.get('bottom_text_italic'),
                         "align": config.get('bottom_text_align'), "margin": config.get('bottom_text_margin')}

    def entry_bottom_style(spec):
        """Per-entry bottom_text_size (pt) overrides the deck's size for that slide (FF 2026-12-05: "thetext at the
        bottom of slide 2 should be much larger"); entries without it keep the deck style."""
        if isinstance(spec, dict) and spec.get('bottom_text_size'):
            return dict(bottom_text_style, size=spec['bottom_text_size'])
        return bottom_text_style
    # Delete the template slide(s) once the slides are built (default off): a template's
    # placeholder picture otherwise stays in the deck as a slide of its own
    remove_template_slide = bool(config.get('remove_template_slide', False))
    manual_position = get_manual_position(config)

    # Get preserve_slides, default to [0, template_slide] if not specified
    preserve_slides = normalize_preserve_slides(
        config.get('preserve_slides', [0, original_template_slide_index])
    )
    template_slide_indices = collect_template_slide_indices(images, original_template_slide_index)

    # Get backup directory, default to 'backups' subfolder in presentation's directory
    if 'backup_dir' in config:
        backup_dir = config['backup_dir']
    else:
        # Create backups folder in same directory as presentation
        ppt_dir = os.path.dirname(os.path.abspath(ppt_file))
        backup_dir = os.path.join(ppt_dir, 'backups')

    # backups: false (opt-in; FF 2026-12-31: "change builder tool to allow none") skips every
    # backup this script makes, so no backups folder is created. Default true: unchanged.
    make_backups = bool(config.get('backups', True))
    if not make_backups:
        print("Backups off (backups: false): no backup is made and no backups folder is created")

    # Handle output_path if specified (template preservation mode)
    output_path = config.get('output_path', None)
    if output_path:
        # Validate output_path
        if os.path.normpath(output_path) == os.path.normpath(ppt_file):
            print(f"[ERROR] output_path cannot be the same as presentation path")
            sys.exit(1)

        # Check output directory exists
        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            print(f"[ERROR] Output directory does not exist: {output_dir}")
            sys.exit(1)
        # The backup + template copy happen after validation (below), so a failed
        # validation leaves the existing output untouched.

    # Validate all template slides exist and have images (read from the template; in
    # output_path mode the output is a copy of it)
    prs = Presentation(ppt_file)
    total_slides = len(prs.slides)

    for slide_index in sorted(template_slide_indices):
        if slide_index >= total_slides:
            print(f"[ERROR] template_slide index {slide_index} out of range")
            print(f"Presentation has {total_slides} slide(s) (indices 0-{total_slides-1})")
            print(f"Note: Slide indices are 0-based (Slide 1 in UI = index 0)")
            sys.exit(1)

        try:
            positions = get_all_image_positions(ppt_file, slide_index)
            if not positions:
                print(f"[ERROR] Template slide {slide_index} has no images")
                print("Add placeholder images to the template slide for auto-positioning")
                sys.exit(1)
            print(f"Template slide {slide_index} validated: {len(positions)} placeholder image(s) found")
        except Exception as e:
            print(f"[ERROR] Could not read template slide {slide_index}: {e}")
            sys.exit(1)

    auto_preserved_templates = template_slide_indices - preserve_slides
    if auto_preserved_templates:
        print(f"Preserving template slide(s) used by config: {sorted(auto_preserved_templates)}")
        preserve_slides.update(auto_preserved_templates)

    template_slide_remap = build_slide_index_remap(total_slides, preserve_slides)
    template_slide_index = template_slide_remap[original_template_slide_index]

    # Step 0: Pre-validate ALL images exist before any destructive operations
    print("Validating all images exist...")
    validation_errors = []

    for i, image_spec in enumerate(images):
        if isinstance(image_spec, list):
            # Multi-image case
            for img_filename in image_spec:
                if os.path.isabs(img_filename):
                    img_path = img_filename
                else:
                    img_path = os.path.join(base_dir, img_filename)

                if not safe_exists(img_path):
                    validation_errors.append(f"Image {i+1} (multi): {img_path}")

        elif isinstance(image_spec, dict):
            if 'images' in image_spec:
                # New multi-image dict format with optional per-entry template_slide
                for img_filename in image_spec['images']:
                    img_path = img_filename if os.path.isabs(img_filename) else os.path.join(base_dir, img_filename)
                    if not safe_exists(img_path):
                        validation_errors.append(f"Image {i+1} (multi-dict): {img_path}")
            else:
                # Legacy dict format
                raw_path = image_spec['path']
                img_path = raw_path if os.path.isabs(raw_path) else os.path.join(base_dir, raw_path)
                if not safe_exists(img_path):
                    validation_errors.append(f"Image {i+1} (dict): {img_path}")

        else:
            # Single string
            img_path = os.path.join(base_dir, image_spec) if not os.path.isabs(image_spec) else image_spec
            if not safe_exists(img_path):
                validation_errors.append(f"Image {i+1}: {img_path}")

    if validation_errors:
        print(f"\n[ERROR] {len(validation_errors)} image(s) not found:")
        for error in validation_errors:
            print(f"  - {error}")
        print("\nNo slides were modified (validation failed before processing)")
        sys.exit(1)

    print(f"All {len(images)} image spec(s) validated successfully\n")

    # Template preservation mode: back up the existing output, then replace it with a fresh
    # copy of the template. Only now, after validation: run earlier, a failed validation
    # had already overwritten the output while reporting "No slides were modified".
    if output_path:
        if os.path.exists(output_path) and not make_backups:
            print(f"[WARNING] Output file exists and will be overwritten (no backup: backups: false)")
        elif os.path.exists(output_path):
            print(f"[WARNING] Output file exists and will be overwritten")
            print(f"Creating backup of existing output file in {backup_dir}...")
            try:
                backups_created = backup_presentation(output_path, backup_base=backup_dir)
                print(f"  Backed up to: {', '.join(backups_created.keys())}")
            except Exception as e:
                # Never overwrite an output that is in no backup tier.
                print(f"[ERROR] Backup of the existing output failed ({e}); not overwriting {output_path}")
                sys.exit(1)

        # Copy template to output location
        try:
            import shutil
            shutil.copy2(ppt_file, output_path)
        except Exception as e:
            print(f"[ERROR] Failed to copy template: {e}")
            sys.exit(1)

        # Update ppt_file to point to output for all subsequent operations
        ppt_file = output_path

        # Add metadata label to template slide in the output file (original numbering:
        # no slide has been deleted yet)
        if add_label:
            try:
                added = add_label_to_existing_slide(ppt_file, original_template_slide_index, base_dir=base_dir)
                if added:
                    print(f"Added metadata label to template slide")
            except Exception as e:
                print(f"[WARNING] Could not add label to template slide: {e}")

    # Step 1: Delete old slides (except preserved ones)

    prs = Presentation(ppt_file)
    total_slides = len(prs.slides)

    # Collect slides to delete (all except preserved)
    slides_to_delete = [idx for idx in range(total_slides) if idx not in preserve_slides]

    # ONE backup of the deck as it was, then all deletions in one save. (A delete_slide
    # per slide backed up each partly deleted state into 'latest'.) In output_path mode
    # ppt_file is a fresh copy of the unchanged template and the output it replaced was
    # backed up above, so backing up here would only overwrite that backup. Called even with
    # nothing to delete: it also drops the template's orphan slide parts.
    delete_slides(ppt_file, slides_to_delete, backup_base=backup_dir,
                  backup=make_backups and not output_path)

    # Step 2: Create new slides from images
    remaining_images = images

    print(f"Inserting {len(remaining_images)} images...")

    success_count = 0
    error_count = 0

    # Open the deck once, add every slide, save once (per-slide open+save was 64 of 72 s for 112 slides)
    deck = Presentation(ppt_file)

    for i, image_spec in enumerate(remaining_images):
        # Handle three cases: list (multi-image), dict (legacy), or string (single image)

        if isinstance(image_spec, list):
            # Multiple images per slide (NEW FEATURE)
            if not image_spec:
                # Empty list - skip with warning
                print(f"[WARNING] Empty image list at index {i+1}, skipping")
                continue

            # Build full paths for all images in the list
            image_paths = []
            for img_filename in image_spec:
                if os.path.isabs(img_filename):
                    img_path = img_filename
                else:
                    img_path = os.path.join(base_dir, img_filename)
                image_paths.append(img_path)

            # Validate all images exist
            all_exist = True
            for img_path in image_paths:
                if not safe_exists(img_path):
                    print(f"[ERROR] Image not found: {img_path}")
                    error_count += 1
                    all_exist = False

            if not all_exist:
                continue  # Skip this slide if any image is missing

            try:
                # Copy template slide and insert multiple images
                new_idx = copy_slide_replace_images(
                    deck,
                    template_slide_index,
                    image_paths,
                    positions=None,  # Auto-detect from template
                    store_metadata=True,
                    add_label=add_label,
                    base_dir=base_dir,
                    label_side=label_side,   # was dropped for plain-list entries only
                    trim_whitespace=trim_whitespace,
                    title_fit=title_fit,
                    title_size=title_size,
                )
                success_count += 1
                print(f"  Created slide with {len(image_paths)} images (slide {new_idx + 1}): {[os.path.basename(p) for p in image_paths]}")
            except Exception as e:
                print(f"[ERROR] Failed on multi-image slide: {e}")
                error_count += 1

        elif isinstance(image_spec, dict):
            if 'images' in image_spec:
                # New: multi-image dict with optional per-entry template_slide override
                original_slide_template = get_image_spec_template_slide(
                    image_spec,
                    original_template_slide_index,
                )
                slide_template = template_slide_remap[original_slide_template]
                image_paths = [
                    img if os.path.isabs(img) else os.path.join(base_dir, img)
                    for img in image_spec['images']
                ]

                all_exist = True
                for img_path in image_paths:
                    if not safe_exists(img_path):
                        print(f"[ERROR] Image not found: {img_path}")
                        error_count += 1
                        all_exist = False

                if not all_exist:
                    continue

                try:
                    slide_title = image_spec.get('title', None)
                    new_idx = copy_slide_replace_images(
                        deck,
                        slide_template,
                        image_paths,
                        # Optional per-entry boxes (inches); default: the template's placeholders
                        positions=image_spec.get('positions'),
                        store_metadata=True,
                        add_label=add_label,
                        base_dir=base_dir,
                        title=slide_title,
                        subtitle=image_spec.get('subtitle'),
                        bottom_text=image_spec.get('bottom_text'),
                        bottom_text_style=entry_bottom_style(image_spec),
                        label_side=label_side,
                        trim_whitespace=trim_whitespace,
                        title_fit=title_fit,
                        title_size=title_size,
                    )
                    success_count += 1
                    print(f"  Created slide with {len(image_paths)} images (slide {new_idx + 1}, template {original_slide_template}): {[os.path.basename(p) for p in image_paths]}")
                except Exception as e:
                    print(f"[ERROR] Failed on multi-image dict slide: {e}")
                    error_count += 1

            else:
                # Legacy dict format (single image with metadata)
                raw_path = image_spec['path']
                image_path = raw_path if os.path.isabs(raw_path) else os.path.join(base_dir, raw_path)

                # Check if image exists
                if not safe_exists(image_path):
                    print(f"[ERROR] Image not found: {image_path}")
                    error_count += 1
                    continue

                slide_template = template_slide_remap[
                    get_image_spec_template_slide(image_spec, original_template_slide_index)]
                try:
                    # Copy template slide and insert image
                    new_idx = copy_slide_replace_image(
                        deck,
                        slide_template,
                        image_path,
                        position=manual_position,  # None: auto-detect from template
                        store_metadata=True,
                        add_label=add_label,
                        base_dir=base_dir,
                        title=image_spec.get('title', None),
                        subtitle=image_spec.get('subtitle'),
                        bottom_text=image_spec.get('bottom_text'),
                        bottom_text_style=entry_bottom_style(image_spec),
                        label_side=label_side,
                        trim_whitespace=trim_whitespace,
                        title_fit=title_fit,
                        title_size=title_size,
                    )
                    success_count += 1
                    print(f"  Created slide: {os.path.basename(image_path)}")
                except Exception as e:
                    print(f"[ERROR] Failed on {os.path.basename(image_path)}: {e}")
                    error_count += 1

        else:
            # Single string (backwards compatible - most common case)
            image_path = os.path.join(base_dir, image_spec)

            # Check if image exists
            if not safe_exists(image_path):
                print(f"[ERROR] Image not found: {image_path}")
                error_count += 1
                continue

            try:
                # Copy template slide and insert image
                new_idx = copy_slide_replace_image(
                    deck,
                    template_slide_index,
                    image_path,
                    position=manual_position,  # None: auto-detect from template
                    store_metadata=True,
                    add_label=add_label,
                    base_dir=base_dir,
                    label_side=label_side,
                    trim_whitespace=trim_whitespace,
                    title_fit=title_fit,
                    title_size=title_size,
                )
                success_count += 1
                print(f"  Created slide: {os.path.basename(image_path)}")
            except Exception as e:
                print(f"[ERROR] Failed on {os.path.basename(image_path)}: {e}")
                error_count += 1

    deck.save(ppt_file)

    # Step 3: Drop the template slide(s), only when every slide was built
    title_slide_text = config.get('title_slide_text')
    if title_slide_text and error_count == 0:
        set_title_slide_text(ppt_file, title_slide_text, config.get('title_slide_size'))

    if remove_template_slide and error_count == 0:
        template_slides = sorted(template_slide_remap[idx] for idx in template_slide_indices)
        delete_slides(ppt_file, template_slides, backup_base=backup_dir, backup=False)
        print(f"Removed template slide(s): {template_slides}")

    corner_note = config.get('corner_note')
    if corner_note and error_count == 0:
        # the built slides are the deck's last len(images) slides, one per images entry, in order
        n_slides = len(Presentation(ppt_file).slides)
        own = {n_slides - len(images) + i: spec.get('corner_note') for i, spec in enumerate(images)
               if isinstance(spec, dict) and 'corner_note' in spec}
        skip = {i for i, v in own.items() if v is False}
        overrides = {i: v for i, v in own.items() if isinstance(v, str)}
        add_corner_note(ppt_file, corner_note, size_pt=config.get('corner_note_size', 16),
                        top_in=config.get('corner_note_top', 0.75), skip=skip, overrides=overrides,
                        at_bottom=config.get('corner_note_position') == 'bottom',
                        italic=bool(config.get('corner_note_italic', False)))

    # Per-entry bulleted side text right of the pictures (side_text: [...], side_text_size; default 18 pt;
    # side_text_gap: inches from the pictures' right edge, default 0.2, negative to start over a PNG's blank margin)
    side = [(i, spec) for i, spec in enumerate(images) if isinstance(spec, dict) and spec.get('side_text')]
    if side and error_count == 0:
        prs = Presentation(ppt_file)
        first = len(prs.slides) - len(images)
        for i, spec in side:
            add_side_text(prs.slides[first + i], list(spec['side_text']), prs.slide_width, prs.slide_height,
                          size_pt=spec.get('side_text_size', 18), gap_in=spec.get('side_text_gap', 0.2))
        prs.save(ppt_file)
        print(f"Side text on {len(side)} slide(s)")

    # Per-entry caption under the pictures (caption: "...", caption_size default 16 pt, caption_gap default 0.05 in)
    caps = [(i, spec) for i, spec in enumerate(images) if isinstance(spec, dict) and spec.get('caption')]
    if caps and error_count == 0:
        prs = Presentation(ppt_file)
        first = len(prs.slides) - len(images)
        for i, spec in caps:
            add_caption(prs.slides[first + i], spec['caption'], prs.slide_height,
                        size_pt=spec.get('caption_size', 16), gap_in=spec.get('caption_gap', 0.05))
        prs.save(ppt_file)
        print(f"Caption on {len(caps)} slide(s)")

    # Text never on the data, every deck (FF 2026-11-20: "it cannot overlap with any data. this needs a hard coded tst
    # (titles too)"; "if it overlaps something needs to moved"): measured as PowerPoint renders each slide; overlapping
    # pictures are moved, and scaled only if they must be, into the band between title and bottom line. Reported, never
    # blocking. `text_clear: false` in the config turns it off.
    if config.get('text_clear', True):
        try:
            from ppt_image_inserter import text_clear
        except ImportError as e:
            text_clear = None
            print(f"[NOTE] text-off-data check skipped (needs PowerPoint on Windows): {e}")
        if text_clear:
            moved = text_clear.fix(ppt_file)
            for m in moved:
                print(f"[TEXT CLEAR] slide {m['slide']}: figure scale {m['scale']}, moved {m['moved_in']} in"
                      + (f" ({m['flag']})" if m['flag'] else ""))
            left = text_clear.check(ppt_file, [m['slide'] for m in moved]) if moved else []   # only moved slides changed
            for line in text_clear.report(left):
                print(f"[TEXT] {line}")
            print(f"Text-off-data check: {len(moved)} slide(s) fixed, {len(left)} overlap(s) left")

    # Clean slide text, every deck (FF 2026-11-19: "no walls of text. no exceptions"). Text checks are reported and
    # never fail the build (FF 2026-11-19: "if I tell you to build it - you build it. period")
    text_problems = lint_presentation(Presentation(ppt_file))
    for problem in text_problems:
        print(f"[TEXT] {problem}")

    # Approved wording only (FF 2026-11-19: "we need to prevent these mistakes...period"): with `approved_text:`
    # set, every slide line not in that file is listed (reported, not a build failure)
    approved_file = config.get('approved_text')
    if approved_file:
        approved_path = Path(approved_file)
        if not approved_path.is_absolute():
            approved_path = Path(config_path).resolve().parent / approved_path
        text_problems = unapproved(deck_strings(Presentation(ppt_file),
                                                normalize=bool(config.get('approved_text_normalize', False))),
                                   load_approved(approved_path))
        for problem in text_problems:
            print(f"[TEXT] {problem}")
        print(f"Approved-text check ({approved_path.name}): {len(text_problems)} line(s) not approved")
    else:
        print("[NOTE] no approved_text in the config: slide wording not checked against approved text")

    # Summary
    print(f"\nComplete: {success_count}/{len(remaining_images)} slides created")
    if output_path:
        print(f"Output: {ppt_file}")
    if error_count > 0:
        print(f"[WARNING] {error_count} error(s) occurred")

    # Exit with error code if any failures
    if error_count > 0:
        sys.exit(1)


if __name__ == "__main__":
    # slide text such as "μm" or "÷" crashed the build's prints on a cp1252 Windows console (2026-12-05)
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if len(sys.argv) != 2:
        print("Usage: python batch_insert_images.py <config.yaml>")
        print("\nExample:")
        print("  python batch_insert_images.py configs/example_config.yaml")
        sys.exit(1)

    config_path = sys.argv[1]

    if not os.path.exists(config_path):
        print(f"Error: Config file not found: {config_path}")
        sys.exit(1)

    main(config_path)
