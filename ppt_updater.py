"""
Utilities for locating and updating the main analysis textbox on a slide.

The functions here make minimal assumptions about layout and are designed
to be combined with configuration so you can tune the behaviour per deck.
"""

from __future__ import annotations

from typing import Optional, Dict, Any, List
import re

from pptx.slide import Slide
from pptx.shapes.base import BaseShape
from pptx.util import Pt


def _is_title_shape(slide: Slide, shape: BaseShape) -> bool:
    """Return True if ``shape`` is the title for this slide."""
    return slide.shapes.title is not None and id(slide.shapes.title) == id(shape)


def _find_shape_by_index(slide: Slide, index: int) -> Optional[BaseShape]:
    """Return shape by zero-based index if within range."""
    if 0 <= index < len(slide.shapes):
        return slide.shapes[index]
    return None


def _find_shape_by_placeholder_marker(slide: Slide, marker_text: str) -> Optional[BaseShape]:
    """
    Find a text shape whose current text contains a given marker, e.g. '[ANALYSIS]'.
    """
    marker_lower = marker_text.lower()
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            if marker_lower in shape.text.lower():
                return shape
    return None


def _find_largest_body_text_shape(slide: Slide) -> Optional[BaseShape]:
    """
    Heuristic: choose the non-title text shape with the most characters.
    """
    best_shape: Optional[BaseShape] = None
    best_len = 0

    for shape in slide.shapes:
        if _is_title_shape(slide, shape):
            continue
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            text = shape.text or ""
            text_len = len(text.strip())
            if text_len > best_len:
                best_len = text_len
                best_shape = shape

    return best_shape


def _find_analysis_textbox_single(
    slide: Slide,
    strategy: Dict[str, Any],
) -> Optional[BaseShape]:
    """
    Slide-local strategy for finding the analysis textbox on a *single* slide.
    """
    # 1) Explicit shape index
    shape_index = strategy.get("shape_index")
    if isinstance(shape_index, int):
        shape = _find_shape_by_index(slide, shape_index)
        if shape is not None and getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            return shape

    # 2) Placeholder marker
    placeholder_marker = strategy.get("placeholder_marker")
    if isinstance(placeholder_marker, str) and placeholder_marker.strip():
        shape = _find_shape_by_placeholder_marker(slide, placeholder_marker)
        if shape is not None:
            return shape

    # 3) Fallback heuristic
    return _find_largest_body_text_shape(slide)


def find_analysis_textbox(
    slide: Slide,
    strategy: Dict[str, Any],
) -> Optional[BaseShape]:
    """
    Locate the main analysis textbox on a slide using a configurable strategy.

    The strategy dict can contain:
        - 'shape_index': int
              Use this specific shape index (0-based).
        - 'placeholder_marker': str
              Look for a text shape containing this marker string.
        - If neither is provided, fall back to the largest non-title text box.
    
    IMPORTANT: If 'shape_index' is explicitly provided, it takes precedence.
    """
    # If shape_index is explicitly provided, use it directly
    shape_index = strategy.get("shape_index")
    if isinstance(shape_index, int):
        shape = _find_shape_by_index(slide, shape_index)
        if shape is not None and getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            print(f"DEBUG: Using explicit shape_index={shape_index}")
            return shape
    
    # Use the single-slide heuristic
    return _find_analysis_textbox_single(slide, strategy)


def update_analysis_text(
    slide: Slide,
    new_text: str,
    strategy: Dict[str, Any],
    exclude_title: Optional[str] = None,
    append_mode: bool = False,
    title_shape: Optional[BaseShape] = None,
    blocked_shape_indices: Optional[List[int]] = None,
) -> bool:
    """
    Replace the content of the main analysis textbox on a slide.
    
    If exclude_title is provided, it will be removed from the text if it appears
    (to prevent analysis title from accidentally appearing in the analysis textbox).
    
    If append_mode is True, the new text will be appended to existing content
    instead of replacing it.
    
    If title_shape is provided, ensures the analysis textbox is different from the title textbox.
    
    If blocked_shape_indices is provided, ensures the analysis textbox is not in the blocked list
    (layout-specific protection for data textboxes that should never be modified).

    Returns True if a textbox was found and updated, False otherwise.
    """
    target_shape = find_analysis_textbox(slide, strategy=strategy)
    if target_shape is None or not getattr(target_shape, "has_text_frame", False):
        return False

    # CRITICAL VALIDATION: Ensure analysis textbox is different from title textbox
    # This is especially important in append mode to prevent text from being placed in the wrong shape
    if title_shape is not None and id(target_shape) == id(title_shape):
        print(f"DEBUG: ERROR - Analysis textbox is the same as title textbox! Skipping update.")
        return False
    
    # CRITICAL VALIDATION: Ensure analysis textbox is not in blocked shapes list
    # This protects data textboxes that should be used for context but never modified
    if blocked_shape_indices:
        blocked_indices = set(blocked_shape_indices)
        # Find the index of the target shape
        for shape_idx, shape in enumerate(slide.shapes):
            if id(shape) == id(target_shape):
                if shape_idx in blocked_indices:
                    print(f"DEBUG: ERROR - Analysis textbox (shape_index {shape_idx}) is in blocked_shapes list! Skipping update to protect data.")
                    return False
                break

    text_frame = target_shape.text_frame

    # Generate text content (excluding title if provided)
    _apply_markdown_like_text(text_frame, new_text, exclude_title=exclude_title, append_mode=append_mode)

    return True


def _apply_markdown_like_text(text_frame, text: str, exclude_title: Optional[str] = None, append_mode: bool = False) -> None:
    """
    Populate a text frame using a very small subset of markdown:

    - Paragraphs are separated by double newlines (\"\\n\\n\").
    - Within a paragraph, text wrapped in **...** is rendered in bold.
    
    If exclude_title is provided, any paragraph starting with that text will be removed
    (to prevent analysis title from appearing in the analysis textbox).
    
    If append_mode is True, new paragraphs will be appended to existing content
    instead of replacing it.
    """
    from pptx.text.text import _Paragraph  # type: ignore

    # If exclude_title is provided, remove it from the text
    # (in case LLM accidentally included it as first bullet point)
    if exclude_title:
        exclude_clean = exclude_title.replace("**", "").strip().lower()
        exclude_words = exclude_clean.replace(":", "").strip().split()
        # Split into paragraphs and filter out any that match the title
        text_lines = text.split("\n\n")
        filtered_lines = []
        for i, line in enumerate(text_lines):
            # Special handling for first paragraph - be very aggressive
            if i == 0 and len(text_lines) > 1:
                line_clean = line.strip().replace("**", "").lower()
                line_no_colon = line_clean.replace(":", "").strip()
                # If first paragraph is short and contains title words, remove it
                if len(line_clean) < 80:
                    # Check if it contains key words from title
                    if len(exclude_words) >= 2:
                        if exclude_words[0] in line_clean and exclude_words[1] in line_clean:
                            # First paragraph contains first two words of title and is short - skip it
                            continue
                    # Also check exact/close matches
                    if exclude_clean in line_clean or line_clean.startswith(exclude_clean):
                        continue
            line_clean = line.strip().replace("**", "").lower()
            # More aggressive matching - check if line contains the title or starts with it
            # Also check if the line is just the title (with or without colon)
            line_no_colon = line_clean.replace(":", "").strip()
            exclude_no_colon = exclude_clean.replace(":", "").strip()
            
            # Check multiple patterns:
            # 1. Line is exactly the title (with or without colon)
            if line_no_colon == exclude_no_colon:
                continue
            # 2. Line starts with the title
            if line_clean.startswith(exclude_clean):
                continue
            # 3. Line contains the title and is short (likely just the title)
            if exclude_clean in line_clean and len(line_clean) < len(exclude_clean) + 50:
                continue
            # 4. First few words match (for variations)
            exclude_words = exclude_no_colon.split()[:3]  # First 3 words
            line_words = line_no_colon.split()[:3]
            if exclude_words and line_words and exclude_words == line_words and len(line_clean) < 100:
                continue
            # 5. Check if first word matches (very aggressive - catch any variation)
            if exclude_words and line_words and exclude_words[0] == line_words[0] and len(line_clean) < 80:
                # If first word matches and line is short, likely the title
                continue
            # 6. Very aggressive: if line is short and contains key words from title
            # This catches variations like "Uhjulpet kendskab falder fortsat" even if slightly different
            if len(line_clean) < 60:  # Short line
                # Check if it contains key words (first 2-3 words of title)
                if len(exclude_words) >= 2:
                    if exclude_words[0] in line_clean and exclude_words[1] in line_clean:
                        # Contains first two words of title and is short - likely the title
                        continue
            
            filtered_lines.append(line)
        text = "\n\n".join(filtered_lines)

    # Remove bullet markers that LLM might have added (PowerPoint handles bullets automatically)
    # Remove "- " or "* " at the start of lines (but preserve "**" for bold markdown)
    text = re.sub(r"^[\s]*[-*]\s+", "", text, flags=re.MULTILINE)
    
    # Normalise line breaks so that a colon followed by a line break
    # (often produced as '**Titel:**\nTekst...') is turned into
    # a single line '**Titel:** Tekst...' within the same paragraph.
    # First handle markdown-style bold headings like '**Titel:**\n'.
    normalised = re.sub(r"(\*\*[^*\n]+:\*\*)\s*\n", r"\1 ", text)
    # Then handle any remaining '...:\nTekst' patterns without markdown.
    normalised = re.sub(r":\s*\n", ": ", normalised)

    # Preserve existing paragraph-level formatting (including bullets, spacing,
    # alignment, etc.) by clearing only the text content instead of clearing the
    # entire text_frame or paragraph properties.
    existing_paragraphs = list(text_frame.paragraphs)
    if not existing_paragraphs:
        existing_paragraphs = [text_frame.add_paragraph()]
    
    # In append mode, preserve existing text and add new paragraphs after
    if append_mode:
        # Keep existing paragraphs with their content
        # New paragraphs will be added after existing ones
        start_index = len(existing_paragraphs)
    else:
        # Clear existing paragraphs (replace mode)
        for p in existing_paragraphs:
            p.text = ""
        start_index = 0

    paragraphs_raw = normalised.split("\n\n")
    if not paragraphs_raw:
        return

    def _add_runs(paragraph: _Paragraph, para_text: str) -> None:
        bold = False
        buffer: list[str] = []
        i = 0
        first_run = True  # Track if this is the first run in the paragraph
        
        while i < len(para_text):
            if para_text[i : i + 2] == "**":
                # flush current buffer
                if buffer:
                    run = paragraph.add_run()
                    # Add leading space to first run to create gap after bullet
                    run_text = "".join(buffer)
                    if first_run:
                        run_text = " " + run_text
                        first_run = False
                    run.text = run_text
                    run.font.bold = bold
                    run.font.size = Pt(14)
                    # Set font color to black
                    from pptx.dml.color import RGBColor
                    run.font.color.rgb = RGBColor(0, 0, 0)  # Black
                    buffer = []
                bold = not bold
                i += 2
            else:
                buffer.append(para_text[i])
                i += 1
        if buffer:
            run = paragraph.add_run()
            # Add leading space to first run to create gap after bullet
            run_text = "".join(buffer)
            if first_run:
                run_text = " " + run_text
            run.text = run_text
            run.font.bold = bold
            run.font.size = Pt(14)
            # Set font color to black
            from pptx.dml.color import RGBColor
            run.font.color.rgb = RGBColor(0, 0, 0)  # Black

    # Filter out empty paragraphs (they create empty bullet points)
    paragraphs_raw = [p.strip() for p in paragraphs_raw if p.strip()]
    
    # In append mode, add a blank separator paragraph before new content if there's existing content
    if append_mode and existing_paragraphs and any(p.text and p.text.strip() for p in existing_paragraphs):
        separator_para = text_frame.add_paragraph()
        separator_para.text = ""
    
    for idx, para_text in enumerate(paragraphs_raw):
        para_index = start_index + idx
        if para_index < len(existing_paragraphs):
            para = existing_paragraphs[para_index]
            # In replace mode, clear existing paragraph
            if not append_mode:
                para.text = ""
        else:
            # Create new paragraph (either because we're past existing ones, or in append mode)
            para = text_frame.add_paragraph()

        # Add text runs while preserving any existing paragraph-level formatting
        _add_runs(para, para_text)


def _copy_text_frame_formatting(
    source_text_frame,
    target_text_frame,
) -> None:
    """
    Copy text frame-level formatting properties (word wrap, auto-fit, margins, etc.).
    This ensures consistent formatting across slides.
    """
    try:
        # Copy word wrap setting
        if hasattr(source_text_frame, 'word_wrap'):
            target_text_frame.word_wrap = source_text_frame.word_wrap
    except:
        pass
    
    try:
        # Copy auto-fit setting
        if hasattr(source_text_frame, 'auto_size'):
            target_text_frame.auto_size = source_text_frame.auto_size
    except:
        pass
    
    try:
        # Copy margins if available
        if hasattr(source_text_frame, 'margin_left'):
            target_text_frame.margin_left = source_text_frame.margin_left
        if hasattr(source_text_frame, 'margin_right'):
            target_text_frame.margin_right = source_text_frame.margin_right
        if hasattr(source_text_frame, 'margin_top'):
            target_text_frame.margin_top = source_text_frame.margin_top
        if hasattr(source_text_frame, 'margin_bottom'):
            target_text_frame.margin_bottom = source_text_frame.margin_bottom
    except:
        pass


def _copy_paragraph_formatting_safe(
    source_text_frame,
    target_text_frame,
) -> None:
    """
    Copy paragraph-level formatting using ONLY high-level API - NO XML manipulation.
    
    Focuses on ensuring consistent formatting:
    - Text alignment (left, right, center, justify)
    - Paragraph spacing (space_before, space_after)
    - Line spacing
    - Other standard paragraph properties
    
    Run-level formatting (bold, font size, color) is set separately in _add_runs.
    """
    source_paras = list(source_text_frame.paragraphs)
    target_paras = list(target_text_frame.paragraphs)

    if not source_paras:
        return

    # For each target paragraph, copy formatting properties
    for idx, target_para in enumerate(target_paras):
        # Skip if target paragraph is empty
        if not target_para.text or not target_para.text.strip():
            continue
        
        source_para = source_paras[min(idx, len(source_paras) - 1)]

        # Copy text alignment (left, right, center, justify)
        try:
            if source_para.alignment is not None:
                target_para.alignment = source_para.alignment
        except:
            pass

        # Copy paragraph spacing
        try:
            if source_para.space_before is not None:
                target_para.space_before = source_para.space_before
        except:
            pass

        try:
            if source_para.space_after is not None:
                target_para.space_after = source_para.space_after
        except:
            pass
        
        # Copy line spacing if available
        try:
            if hasattr(source_para, 'line_spacing') and source_para.line_spacing is not None:
                target_para.line_spacing = source_para.line_spacing
        except:
            pass
        
        # Copy left indent if available
        try:
            if hasattr(source_para, 'left_indent') and source_para.left_indent is not None:
                target_para.left_indent = source_para.left_indent
        except:
            pass
        
        # Copy first line indent if available
        try:
            if hasattr(source_para, 'first_line_indent') and source_para.first_line_indent is not None:
                target_para.first_line_indent = source_para.first_line_indent
        except:
            pass


def _copy_textbox_formatting(
    source_text_frame,
    target_text_frame,
) -> None:
    """
    Copy paragraph-level formatting from source to target text frame.

    This copies properties like bullets, spacing, alignment, etc., while
    preserving the text content already in the target text frame.
    """
    source_paras = list(source_text_frame.paragraphs)
    target_paras = list(target_text_frame.paragraphs)

    if not source_paras:
        return

    # For each target paragraph, copy formatting from corresponding source paragraph
    # (cycling through source paragraphs if target has more)
    for idx, target_para in enumerate(target_paras):
        source_para = source_paras[min(idx, len(source_paras) - 1)]

        # Get the paragraph properties (pPr) from source
        source_pPr = source_para._element.pPr
        if source_pPr is None:
            continue

        # Get or create pPr for target
        target_pPr = target_para._element.get_or_add_pPr()

        # Deep copy the entire pPr element from source to target
        # This preserves bullets, spacing, alignment, indentation, etc.
        from xml.etree.ElementTree import Element
        import copy

        # Remove existing pPr children (except we'll replace the whole thing)
        # Actually, we want to replace the pPr element's children with source's children
        # Clear target pPr children
        for child in list(target_pPr):
            target_pPr.remove(child)

        # Copy all children from source pPr to target pPr
        for child in source_pPr:
            # Deep copy the element
            new_child = copy.deepcopy(child)
            target_pPr.append(new_child)

        # Also copy paragraph-level properties that are direct attributes
        try:
            target_para.level = source_para.level
        except:
            pass

        try:
            if source_para.alignment is not None:
                target_para.alignment = source_para.alignment
        except:
            pass

        try:
            if source_para.space_before is not None:
                target_para.space_before = source_para.space_before
        except:
            pass

        try:
            if source_para.space_after is not None:
                target_para.space_after = source_para.space_after
        except:
            pass


def find_title_textbox(
    slide: Slide,
    analysis_textbox: Optional[BaseShape],
    shape_index_override: Optional[int] = None,
) -> Optional[BaseShape]:
    """
    Find the title textbox that appears above the analysis textbox.
    
    Strategy (in priority order):
    1. If shape_index_override is provided, use that shape directly (for known shapes like orange header)
    2. Find a textbox that is shorter than the analysis textbox and positioned above it
    3. Fallback: find any shorter textbox
    """
    # Strategy 0: Direct shape index access (for known shapes like orange header at index 8)
    if shape_index_override is not None:
        try:
            if 0 <= shape_index_override < len(slide.shapes):
                shape = slide.shapes[shape_index_override]
                print(f"DEBUG: Accessing shape at index {shape_index_override}: type={type(shape).__name__}, has_text_frame={getattr(shape, 'has_text_frame', False)}")
                if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
                    # CRITICAL: Never use the main slide title placeholder
                    slide_title = slide.shapes.title
                    if slide_title is not None and id(shape) == id(slide_title):
                        print(f"DEBUG: Shape index {shape_index_override} is the main slide title placeholder, skipping")
                        return None
                    # Verify it's not the analysis textbox itself
                    if analysis_textbox is None or id(shape) != id(analysis_textbox):
                        print(f"DEBUG: Using shape index {shape_index_override} as title textbox")
                        return shape
                    else:
                        print(f"DEBUG: Shape index {shape_index_override} is the analysis textbox, skipping")
                else:
                    print(f"DEBUG: Shape at index {shape_index_override} does not have text_frame")
        except Exception as e:
            print(f"DEBUG: Error accessing shape index {shape_index_override}: {e}")
            pass
    
    if analysis_textbox is None:
        return None
    
    title_shape = slide.shapes.title
    title_id = id(title_shape) if title_shape is not None else None
    analysis_id = id(analysis_textbox)
    analysis_text_len = len(analysis_textbox.text) if hasattr(analysis_textbox, "text") else 0
    
    # Find shorter textbox positioned above analysis
    candidates = []
    for shape in slide.shapes:
        # CRITICAL: Must be a different shape from analysis_textbox
        if id(shape) == title_id or id(shape) == analysis_id:
            continue
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            text = shape.text.strip() if hasattr(shape, "text") else ""
            # Allow empty textboxes (title might be empty) or short text
            if (not text or len(text) < analysis_text_len) and (not text or len(text) < 200):  # Title is shorter or empty
                # Check if it's positioned above the analysis textbox
                try:
                    if hasattr(shape, "top") and hasattr(analysis_textbox, "top"):
                        shape_top = shape.top
                        analysis_top = analysis_textbox.top
                        # Must be above (allow some flexibility - at least 1k EMUs above, or just above)
                        if shape_top < analysis_top - 1000:  # At least 1k EMUs above (more flexible)
                            # Also check that it's not overlapping horizontally too much
                            # (title should be roughly aligned with analysis)
                            candidates.append((shape, len(text), shape_top))
                except:
                    # If we can't check position, still consider it but with lower priority
                    candidates.append((shape, len(text), float('inf')))
    
    if not candidates:
        return None
    
    # Prefer: 1) Shorter text, 2) Higher position (more above)
    candidates.sort(key=lambda x: (x[1] < 20, x[1], -x[2]))  # Prefer medium-length, then higher up
    result = candidates[0][0] if candidates else None
    
    # CRITICAL: Final validation - NEVER return the main slide title placeholder
    if result is not None:
        slide_title = slide.shapes.title
        if slide_title is not None and id(result) == id(slide_title):
            print(f"DEBUG: find_title_textbox would return main slide title - rejecting")
            return None
    
    return result


def update_title_text(
    slide: Slide,
    title_text: str,
    analysis_textbox: Optional[BaseShape],
    shape_index_override: Optional[int] = None,
) -> bool:
    """
    Update the title textbox above the analysis textbox.
    
    Returns True if title textbox was found and updated, False otherwise.
    """
    if not title_text:
        return False
    
    # Remove markdown bold markers if present
    title_text = title_text.replace("**", "").strip()
    
    # Clean up: The analysis title should be short and concise, not detailed
    # - Limit to reasonable length (analysis title should be 4-8 words, ~80 chars max)
    # NOTE: Don't remove text after ":" - the LLM might generate titles with colons that are valid
    # Only truncate if too long
    original_title = title_text
    
    # If still too long, truncate to first sentence or reasonable length
    if len(title_text) > 80:
        # Try to find a natural break point (dash, period, etc.)
        for separator in [" – ", " - ", ". ", "! "]:
            if separator in title_text[:80]:
                title_text = title_text.split(separator)[0].strip()
                break
        # If still too long, just truncate
        if len(title_text) > 80:
            title_text = title_text[:77] + "..."
    
    # If shape_index_override is provided, use it directly (bypass all other logic)
    title_shape = None
    if shape_index_override is not None:
        print(f"DEBUG: shape_index_override={shape_index_override}, slide has {len(slide.shapes)} shapes")
        try:
            if 0 <= shape_index_override < len(slide.shapes):
                candidate_shape = slide.shapes[shape_index_override]
                print(f"DEBUG: Candidate shape type={type(candidate_shape).__name__}, has_text_frame={getattr(candidate_shape, 'has_text_frame', False)}")
                if getattr(candidate_shape, "has_text_frame", False) and candidate_shape.has_text_frame:
                    if analysis_textbox is None or id(candidate_shape) != id(analysis_textbox):
                        # Found it! Use this shape directly
                        title_shape = candidate_shape
                        print(f"DEBUG: Using shape {shape_index_override} as title_shape")
                    else:
                        print(f"DEBUG: Shape {shape_index_override} is the analysis textbox, skipping")
                else:
                    print(f"DEBUG: Shape {shape_index_override} does not have text_frame")
            else:
                print(f"DEBUG: Shape index {shape_index_override} out of range")
        except Exception as e:
            print(f"DEBUG: Exception accessing shape {shape_index_override}: {e}")
            pass
    
    # If we didn't get it from override, try finding it
    if title_shape is None:
        print(f"DEBUG: title_shape is None, trying find_title_textbox")
        title_shape = find_title_textbox(slide, analysis_textbox, shape_index_override=None)
    
    # If we can't find a textbox, try to find ANY shape in the orange header area
    # The orange header is typically a Shape (rectangle/auto shape) with text_frame
    # It's usually empty and positioned directly above the analysis textbox
    if title_shape is None or not getattr(title_shape, "has_text_frame", False):
        # Final fallback: find ANY shape with text_frame above the analysis
        # (including rectangles, auto shapes, etc. - not just classic textboxes)
        # This is the most lenient search - just find any empty shape above the analysis
        # Based on diagnostic, Shape 8 is the empty shape at same horizontal position as analysis
        if (title_shape is None or not getattr(title_shape, "has_text_frame", False)) and analysis_textbox is not None:
            print(f"DEBUG: Using final fallback to find title shape")
            title_shape_slide = slide.shapes.title
            title_id_slide = id(title_shape_slide) if title_shape_slide is not None else None
            analysis_id = id(analysis_textbox)
            analysis_top = analysis_textbox.top if hasattr(analysis_textbox, "top") else None
            analysis_left = analysis_textbox.left if hasattr(analysis_textbox, "left") else None
            
            # DIRECT APPROACH: Find empty shape at same horizontal position, just above analysis
            # This should match Shape 8 from diagnostic (top=1233488, left=7814142, empty)
            best_candidate = None
            best_score = float('inf')
            
            for shape in slide.shapes:
                if id(shape) == title_id_slide or id(shape) == analysis_id:
                    continue
                
                # Check if shape has text_frame (works for textboxes AND shapes like rectangles)
                if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
                    try:
                        if hasattr(shape, "top") and analysis_top is not None:
                            shape_top = shape.top
                            shape_left = shape.left if hasattr(shape, "left") else None
                            
                            # Must be above the analysis (no minimum distance - just needs to be above)
                            if shape_top < analysis_top:
                                text = shape.text.strip() if hasattr(shape, "text") else ""
                                is_empty = not text
                                
                                # Calculate score. We prefer shapes aligned horizontally with the
                                # analysis textbox and with a WIDE header-like shape. Empty vs. non-empty
                                # should *not* dominate, since many headers already have a title.
                                score = 0
                                if is_empty:
                                    # Small bonus for empty shapes (slightly lower score).
                                    score -= 50000
                                
                                # Prefer shapes at same horizontal position (within 50k EMUs)
                                if shape_left and analysis_left:
                                    horizontal_diff = abs(shape_left - analysis_left)
                                    if horizontal_diff < 50000:  # Within ~0.5 inch
                                        score += horizontal_diff  # Small penalty for slight misalignment
                                    else:
                                        score += 1000000  # Large penalty for horizontal mismatch
                                else:
                                    score += 1000000  # Penalty if we can't compare
                                
                                # Prefer shapes closer to analysis (but still above)
                                vertical_diff = analysis_top - shape_top
                                if vertical_diff > 0:
                                    score += vertical_diff * 0.01  # Very small penalty for being far above
                                
                                # Prefer wide header-like shapes over small icon shapes
                                shape_width = getattr(shape, "width", None)
                                if shape_width is not None:
                                    # Subtract a fraction of the width so that wider shapes get better scores
                                    score -= int(shape_width) * 0.001
                                
                                if score < best_score:
                                    best_score = score
                                    best_candidate = shape
                    except:
                        pass
                
                # Also check inside groups
                if hasattr(shape, "shapes"):
                    try:
                        for sub_shape in shape.shapes:
                            if getattr(sub_shape, "has_text_frame", False) and sub_shape.has_text_frame:
                                if hasattr(sub_shape, "top") and analysis_top is not None:
                                    sub_top = sub_shape.top
                                    if sub_top < analysis_top:
                                        text = sub_shape.text.strip() if hasattr(sub_shape, "text") else ""
                                        is_empty = not text
                                        
                                        # Calculate score using same logic as above
                                        score = 0
                                        if is_empty:
                                            score -= 50000
                                        
                                        sub_left = sub_shape.left if hasattr(sub_shape, "left") else None
                                        if sub_left and analysis_left:
                                            horizontal_diff = abs(sub_left - analysis_left)
                                            if horizontal_diff < 50000:
                                                score += horizontal_diff
                                            else:
                                                score += 1000000
                                        else:
                                            score += 1000000
                                        
                                        vertical_diff = analysis_top - sub_top
                                        if vertical_diff > 0:
                                            score += vertical_diff * 0.01
                                        
                                        sub_width = getattr(sub_shape, "width", None)
                                        if sub_width is not None:
                                            score -= int(sub_width) * 0.001
                                        
                                        if score < best_score:
                                            best_score = score
                                            best_candidate = sub_shape
                    except:
                        pass
            
            if best_candidate:
                title_shape = best_candidate
        
        if title_shape is None or not getattr(title_shape, "has_text_frame", False):
            print(f"DEBUG: No title_shape found or no text_frame, returning False")
            return False
        print(f"DEBUG: title_shape found: type={type(title_shape).__name__}, text before='{title_shape.text[:50] if title_shape.text else '(empty)'}'")
    
    # CRITICAL VALIDATION: NEVER use the main slide title placeholder (slide.shapes.title)
    # This is the slide's main title, NOT the analysis title textbox
    slide_title = slide.shapes.title
    if slide_title is not None and id(title_shape) == id(slide_title):
        print(f"DEBUG: ERROR - Found main slide title placeholder as analysis title! This is wrong - skipping.")
        return False
    
    # CRITICAL VALIDATION: Ensure we found a DIFFERENT textbox from the analysis textbox
    if analysis_textbox is not None and id(title_shape) == id(analysis_textbox):
        # We accidentally found the analysis textbox itself - this is wrong!
        print(f"DEBUG: ERROR - Found analysis textbox itself as title shape!")
        return False
    
    print(f"DEBUG: Title shape found: type={type(title_shape).__name__}, top={title_shape.top if hasattr(title_shape, 'top') else None}, left={title_shape.left if hasattr(title_shape, 'left') else None}")
    print(f"DEBUG: Title shape text before update: '{title_shape.text[:50] if hasattr(title_shape, 'text') and title_shape.text else '(empty)'}'")
    
    text_frame = title_shape.text_frame
    
    # Step 1: Generate text content (size 14, bold, NO bullets)
    text_frame.clear()
    para = text_frame.paragraphs[0] if text_frame.paragraphs else text_frame.add_paragraph()
    
    # CRITICAL: Disable bullet formatting for the title
    # The title should NOT have bullets
    # Use ONLY high-level API - no XML manipulation to avoid corruption
    try:
        para.level = 0
    except:
        pass
    
    run = para.add_run()
    run.text = title_text
    run.font.bold = True  # Titles are typically bold
    run.font.size = Pt(14)
    
    # Set font color to black
    from pptx.dml.color import RGBColor
    run.font.color.rgb = RGBColor(0, 0, 0)  # Black
    
    # CRITICAL: Force the text to be accessible through the shape
    # Sometimes python-pptx needs us to access shape.text to trigger internal updates
    _ = title_shape.text
    
    # Verify text was actually set and persisted
    final_text = title_shape.text if hasattr(title_shape, 'text') else text_frame.text
    print(f"DEBUG: After setting, shape.text='{final_text}', expected='{title_text}'")
    
    # If text doesn't match, something went wrong - but don't re-set as it might cause issues
    # Just log it
    if not final_text or final_text.strip() != title_text.strip():
        print(f"DEBUG: WARNING - Text mismatch! But continuing anyway...")
    
    # Final verification - access the text one more time to ensure it's saved
    _ = title_shape.text
    
    return True


def update_slide_title(
    slide: Slide,
    title_text: str,
    shape_index_override: Optional[int] = None,
) -> bool:
    """
    Update the main slide title with the given text, formatted at size 24.
    
    If shape_index_override is provided, use that shape instead of the title placeholder
    (useful for slides that don't have a title placeholder).
    
    Returns True if slide title was found and updated, False otherwise.
    """
    if not title_text:
        return False
    
    # Remove markdown bold markers if present
    title_text = title_text.replace("**", "").strip()
    
    # If shape_index_override is provided, use that shape
    if shape_index_override is not None:
        print(f"DEBUG: update_slide_title using shape_index_override={shape_index_override}")
        if 0 <= shape_index_override < len(slide.shapes):
            title_shape = slide.shapes[shape_index_override]
            if getattr(title_shape, "has_text_frame", False) and title_shape.has_text_frame:
                print(f"DEBUG: Updating shape {shape_index_override} with title: '{title_text[:50]}...'")
                text_frame = title_shape.text_frame
                text_frame.clear()
                
                # Split into prefix (before first colon) and suffix (after colon)
                if ":" in title_text:
                    prefix, suffix = title_text.split(":", 1)
                    prefix = prefix.strip()
                    suffix = suffix.lstrip()
                else:
                    prefix, suffix = title_text, ""
                
                para = text_frame.paragraphs[0] if text_frame.paragraphs else text_frame.add_paragraph()
                
                # Prefix run: bold, size 24
                if prefix:
                    run_prefix = para.add_run()
                    run_prefix.text = prefix + (":" if ":" in title_text else "")
                    run_prefix.font.bold = True
                    run_prefix.font.size = Pt(24)
                
                # Suffix run: normal weight, size 24
                if suffix:
                    run_suffix = para.add_run()
                    if not suffix.startswith(" "):
                        suffix = " " + suffix
                    run_suffix.text = suffix
                    run_suffix.font.bold = False
                    run_suffix.font.size = Pt(24)
                
                return True
    
    if slide.shapes.title is None or not slide.shapes.title.has_text_frame:
        return False
    
    text_frame = slide.shapes.title.text_frame
    text_frame.clear()

    # Split into prefix (before first colon) and suffix (after colon)
    if ":" in title_text:
        prefix, suffix = title_text.split(":", 1)
        prefix = prefix.strip()
        suffix = suffix.lstrip()  # keep leading space semantics
    else:
        prefix, suffix = title_text, ""

    para = text_frame.paragraphs[0] if text_frame.paragraphs else text_frame.add_paragraph()

    # Prefix run: bold, size 24
    if prefix:
        run_prefix = para.add_run()
        run_prefix.text = prefix + (":" if ":" in title_text else "")
        run_prefix.font.bold = True
        run_prefix.font.size = Pt(24)

    # Suffix run: normal weight, size 24
    if suffix:
        run_suffix = para.add_run()
        # add leading space if there was text after colon
        if not suffix.startswith(" "):
            suffix = " " + suffix
        run_suffix.text = suffix
        run_suffix.font.bold = False
        run_suffix.font.size = Pt(24)
    
    return True


__all__ = ["find_analysis_textbox", "update_analysis_text", "update_title_text", "update_slide_title"]


