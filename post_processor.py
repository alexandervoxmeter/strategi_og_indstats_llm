"""
Post-processing module for enforcing consistent formatting across analysis text boxes.

This module runs after the main pipeline and applies formatting rules to analysis
text boxes (those containing LLM-generated content), ensuring consistency in:
- Paragraph spacing (line breaks between points)
- Text alignment (left, right, center, or justify)
- Line spacing
- Number rounding (percentages to 1 decimal place)

IMPORTANT: Data text boxes (containing structured data, percentages, labels) are
automatically identified and skipped to prevent overflow and formatting issues.
Only analysis text boxes are modified.
"""

from __future__ import annotations

import re
from typing import List, Optional
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt, Inches


def _is_data_textbox(text_frame) -> bool:
    """
    Determine if a text box contains structured data that should NOT be modified.
    
    Data text boxes typically contain:
    - Percentages and numbers in structured format
    - Short labels with colons (e.g., "6 måneder:", "1 år:")
    - Structured lists without bullets
    - Text that looks like data summaries rather than analysis
    
    Returns True if this looks like a data text box that should be skipped.
    """
    if not text_frame.paragraphs:
        return False
    
    # Get all text from the text frame
    full_text = text_frame.text.strip()
    if not full_text:
        return False
    
    # Count patterns that indicate structured data
    data_indicators = 0
    
    # Pattern 1: Contains percentages with structured format (e.g., "51,6%", "8,4%")
    percentage_pattern = re.compile(r'\d+[,.]\d+\s*%')
    if percentage_pattern.search(full_text):
        data_indicators += 1
    
    # Pattern 2: Contains structured labels with colons (e.g., "6 måneder:", "1 år:", "Bedste udvikling:")
    structured_label_pattern = re.compile(r'(?:^\d+\s*(?:måneder?|år|år|uge|uger):|^[A-ZÆØÅ][a-zæøå]+\s+udvikling:)', re.MULTILINE)
    if structured_label_pattern.search(full_text):
        data_indicators += 1
    
    # Pattern 3: Short text with multiple colons (likely structured data)
    if len(full_text) < 500 and full_text.count(':') >= 2:
        data_indicators += 1
    
    # Pattern 4: Contains patterns like "= En stigning på" or "= Et fald på" (data summaries)
    if re.search(r'=\s*(?:En|Et)\s+(?:stigning|fald)', full_text, re.IGNORECASE):
        data_indicators += 1
    
    # Pattern 5: Very short text (likely labels, not analysis)
    if len(full_text) < 100:
        data_indicators += 1
    
    # Pattern 6: No bullet points and contains numbers/percentages (structured data, not analysis)
    has_bullets = any(para.level > 0 for para in text_frame.paragraphs if para.text.strip())
    if not has_bullets and percentage_pattern.search(full_text):
        data_indicators += 1
    
    # If we have 2+ indicators, this is likely a data text box
    return data_indicators >= 2


def apply_consistent_formatting(
    prs: Presentation,
    slides_to_process: List[int],
    config: dict,
) -> None:
    """
    Apply consistent formatting to analysis text boxes on specified slides.
    
    This function enforces:
    - Consistent paragraph spacing (space_before, space_after)
    - Right margin alignment (or left, depending on config)
    - Consistent line spacing
    - Proper line breaks between bullet points
    
    IMPORTANT: This function ONLY modifies analysis text boxes (those containing
    LLM-generated analysis). Data text boxes (containing structured data, percentages,
    labels) are skipped to prevent overflow and formatting issues.
    
    Args:
        prs: The PowerPoint presentation object
        slides_to_process: List of slide numbers (1-indexed) to process
        config: Configuration dictionary that may contain formatting settings
    """
    formatting_config = config.get("formatting", {})
    
    # Default formatting settings
    # If values are numbers, convert to Pt (points), otherwise assume they're already Pt objects
    spacing_before_val = formatting_config.get("paragraph_spacing_before", 6)
    spacing_after_val = formatting_config.get("paragraph_spacing_after", 6)
    paragraph_spacing_before = Pt(spacing_before_val) if isinstance(spacing_before_val, (int, float)) else spacing_before_val
    paragraph_spacing_after = Pt(spacing_after_val) if isinstance(spacing_after_val, (int, float)) else spacing_after_val
    line_spacing = formatting_config.get("line_spacing", 1.15)  # 1.15x line spacing
    text_alignment = formatting_config.get("text_alignment", "left")  # "left", "right", "center", "justify"
    
    # Convert text alignment string to enum
    alignment_map = {
        "left": PP_ALIGN.LEFT,
        "right": PP_ALIGN.RIGHT,
        "center": PP_ALIGN.CENTER,
        "justify": PP_ALIGN.JUSTIFY,
    }
    alignment_enum = alignment_map.get(text_alignment.lower(), PP_ALIGN.LEFT)
    
    print(f"\n=== Post-processing: Applying consistent formatting ===")
    print(f"Processing {len(slides_to_process)} slides...")
    print(f"Settings: spacing_before={paragraph_spacing_before}, spacing_after={paragraph_spacing_after}, "
          f"line_spacing={line_spacing}, alignment={text_alignment}")
    
    processed_count = 0
    
    # Get blocked shapes from config
    strategy_root = config.get("analysis_textbox_strategy", {})
    overrides = strategy_root.get("overrides", {})
    
    for slide_num in slides_to_process:
        # Convert to 0-indexed
        slide_idx = slide_num - 1
        if slide_idx < 0 or slide_idx >= len(prs.slides):
            print(f"Warning: Slide {slide_num} is out of range, skipping")
            continue
        
        slide = prs.slides[slide_idx]
        textbox_count = 0
        skipped_count = 0
        
        # Get blocked shapes for this slide
        slide_key = str(slide_num)
        slide_override = overrides.get(slide_key, {})
        blocked_shapes = set(slide_override.get("blocked_shapes", [])) if isinstance(slide_override, dict) else set()
        
        # Process all shapes with text frames on this slide
        for shape_idx, shape in enumerate(slide.shapes):
            # Skip blocked shapes (layout-specific protection) - CHECK FIRST before any processing
            if shape_idx in blocked_shapes:
                if slide_num == 13:  # Debug for slide 13
                    print(f"DEBUG: Slide 13 - Skipping blocked shape {shape_idx} in apply_consistent_formatting")
                skipped_count += 1
                continue
            if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
                continue
            
            # Skip the main slide title placeholder (we don't want to format that)
            if slide.shapes.title is not None and id(shape) == id(slide.shapes.title):
                continue
            
            text_frame = shape.text_frame
            if not text_frame.paragraphs:
                continue
            
            # CRITICAL: Skip data text boxes to prevent overflow
            # These contain structured data (percentages, labels) that should not be modified
            if _is_data_textbox(text_frame):
                skipped_count += 1
                continue
            
            # Apply formatting to all paragraphs in this text box
            for para in text_frame.paragraphs:
                # Skip empty paragraphs
                if not para.text or not para.text.strip():
                    continue
                
                # Set paragraph spacing
                try:
                    para.space_before = paragraph_spacing_before
                except:
                    pass
                
                try:
                    para.space_after = paragraph_spacing_after
                except:
                    pass
                
                # Set line spacing
                try:
                    para.line_spacing = line_spacing
                except:
                    pass
                
                # Set text alignment
                try:
                    para.alignment = alignment_enum
                except:
                    pass
            
            textbox_count += 1
        
        if textbox_count > 0 or skipped_count > 0:
            processed_count += 1
            print(f"  Slide {slide_num}: Formatted {textbox_count} text box(es), skipped {skipped_count} data text box(es)")
    
    print(f"\nPost-processing complete: Formatted text boxes on {processed_count} slides")


def ensure_line_breaks_between_points(
    prs: Presentation,
    slides_to_process: List[int],
    config: dict,
) -> None:
    """
    Ensure there are never more than 1 line break (empty paragraph) between points.
    
    This function removes excessive empty paragraphs, ensuring that between any two
    non-empty paragraphs, there is at most one empty paragraph for visual separation.
    
    IMPORTANT: This function ONLY modifies analysis text boxes. Data text boxes
    (containing structured data, percentages, labels) are skipped to prevent overflow.
    
    Args:
        prs: The PowerPoint presentation object
        slides_to_process: List of slide numbers (1-indexed) to process
        config: Configuration dictionary (for potential future use)
    """
    print(f"\n=== Post-processing: Ensuring proper line breaks (max 1 between points) ===")
    
    processed_count = 0
    
    for slide_num in slides_to_process:
        slide_idx = slide_num - 1
        if slide_idx < 0 or slide_idx >= len(prs.slides):
            continue
        
        slide = prs.slides[slide_idx]
        modified_count = 0
        skipped_count = 0
        
        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
                continue
            
            # Skip the main slide title placeholder
            if slide.shapes.title is not None and id(shape) == id(slide.shapes.title):
                continue
            
            text_frame = shape.text_frame
            
            # CRITICAL: Skip data text boxes to prevent overflow
            # These contain structured data (percentages, labels) that should not be modified
            if _is_data_textbox(text_frame):
                skipped_count += 1
                continue
            
            paragraphs = list(text_frame.paragraphs)
            
            if len(paragraphs) < 2:
                continue  # Need at least 2 paragraphs to have breaks between them
            
            # Track which paragraphs to remove
            paragraphs_to_remove = []
            
            # Find sequences of multiple consecutive empty paragraphs
            i = 0
            while i < len(paragraphs):
                para = paragraphs[i]
                is_empty = not para.text or not para.text.strip()
                
                if is_empty:
                    # Found an empty paragraph - check how many consecutive empty ones follow
                    empty_count = 1
                    j = i + 1
                    while j < len(paragraphs):
                        next_para = paragraphs[j]
                        if not next_para.text or not next_para.text.strip():
                            empty_count += 1
                            j += 1
                        else:
                            break
                    
                    # If we have more than 1 empty paragraph in a row, mark extras for removal
                    if empty_count > 1:
                        # Keep the first empty one, mark the rest for removal
                        for k in range(i + 1, i + empty_count):
                            if k < len(paragraphs):
                                paragraphs_to_remove.append(paragraphs[k])
                        i = i + empty_count - 1  # Skip past the empty ones we've processed
                
                i += 1
            
            # Remove the marked paragraphs (in reverse order to maintain indices)
            if paragraphs_to_remove:
                # We need to remove paragraphs by clearing their text and merging
                # Since python-pptx doesn't easily allow paragraph deletion, we'll
                # clear excessive empty paragraphs by setting their text to empty
                # and ensuring spacing is handled by space_after instead
                for para in paragraphs_to_remove:
                    try:
                        # Clear the paragraph text if it's empty
                        if not para.text or not para.text.strip():
                            para.text = ""
                            # Also set spacing to 0 to minimize visual impact
                            try:
                                para.space_before = Pt(0)
                                para.space_after = Pt(0)
                            except:
                                pass
                    except:
                        pass
                
                modified_count += 1
        
        if modified_count > 0 or skipped_count > 0:
            processed_count += 1
            print(f"  Slide {slide_num}: Cleaned up excessive line breaks in {modified_count} text box(es), skipped {skipped_count} data text box(es)")
    
    print(f"Line break cleanup complete: Processed {processed_count} slides")


def round_numbers_in_text(
    prs: Presentation,
    slides_to_process: List[int],
    config: dict,
) -> None:
    """
    Round numbers in text boxes to appropriate precision.
    
    This function:
    - Rounds percentages to 1 decimal place (e.g., 8.4003% → 8.4%)
    - Rounds other decimal numbers to 1 decimal place if they appear to be percentages
    - Preserves integers and whole numbers
    
    Args:
        prs: The PowerPoint presentation object
        slides_to_process: List of slide numbers (1-indexed) to process
    """
    print(f"\n=== Post-processing: Rounding numbers to appropriate precision ===")
    
    # Pattern to match percentages with excessive precision (more than 1 decimal)
    # Matches: 8.4003%, 15.1237%, 51.63%, etc.
    percentage_pattern = re.compile(r'(\d+)\.(\d{2,})%')
    
    # Pattern to match decimal numbers that might be percentages (without % sign)
    # Only match if they're in a context that suggests percentage (0-100 range with many decimals)
    decimal_pattern = re.compile(r'\b(\d{1,2})\.(\d{2,})\b')
    
    # Get blocked shapes from config
    strategy_root = config.get("analysis_textbox_strategy", {})
    overrides = strategy_root.get("overrides", {})
    
    processed_count = 0
    
    for slide_num in slides_to_process:
        slide_idx = slide_num - 1
        if slide_idx < 0 or slide_idx >= len(prs.slides):
            continue
        
        slide = prs.slides[slide_idx]
        modified_count = 0
        skipped_count = 0
        
        # Get blocked shapes for this slide
        slide_key = str(slide_num)
        slide_override = overrides.get(slide_key, {})
        blocked_shapes = set(slide_override.get("blocked_shapes", [])) if isinstance(slide_override, dict) else set()
        
        for shape_idx, shape in enumerate(slide.shapes):
            # Skip blocked shapes (layout-specific protection) - CHECK FIRST before any processing
            if shape_idx in blocked_shapes:
                if slide_num == 13:  # Debug for slide 13
                    print(f"DEBUG: Slide 13 - Skipping blocked shape {shape_idx} in round_numbers_in_text")
                skipped_count += 1
                continue
                
            if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
                continue
            
            # Skip the main slide title placeholder
            if slide.shapes.title is not None and id(shape) == id(slide.shapes.title):
                continue
            
            text_frame = shape.text_frame
            
            # CRITICAL: Skip data text boxes to prevent any modifications
            # These contain structured data that should remain untouched
            if _is_data_textbox(text_frame):
                skipped_count += 1
                continue
            
            original_text = text_frame.text
            
            if not original_text:
                continue
            
            # Round percentages (e.g., 8.4003% → 8.4%)
            def round_percentage(match):
                whole_part = match.group(1)
                decimal_part = match.group(2)
                # Round to 1 decimal place
                try:
                    value = float(f"{whole_part}.{decimal_part}")
                    rounded = round(value, 1)
                    return f"{rounded:.1f}%"
                except ValueError:
                    return match.group(0)  # Return original if parsing fails
            
            # Round percentages with % sign
            new_text = percentage_pattern.sub(round_percentage, original_text)
            
            # Round decimal numbers that appear to be percentages (0-100 range with 2+ decimals)
            # BUT: Don't match numbers that are part of larger numbers with thousand separators
            # (e.g., don't match "2.981" in "2.981.000")
            def round_decimal(match):
                whole_part = match.group(1)
                decimal_part = match.group(2)
                try:
                    value = float(f"{whole_part}.{decimal_part}")
                    # Only round if it's in the 0-100 range (likely a percentage)
                    # AND if it's not part of a larger number (check context)
                    match_start = match.start()
                    match_end = match.end()
                    # Check if there's a digit or dot immediately after (would indicate larger number)
                    if match_end < len(original_text) and (original_text[match_end].isdigit() or original_text[match_end] == '.'):
                        # This is part of a larger number, don't round
                        return match.group(0)
                    if 0 <= value <= 100 and len(decimal_part) > 1:
                        rounded = round(value, 1)
                        # Only change if rounding actually changed the value
                        if abs(rounded - value) > 0.01:
                            return f"{rounded:.1f}"
                except ValueError:
                    pass
                return match.group(0)  # Return original if not a percentage-like number
            
            new_text = decimal_pattern.sub(round_decimal, new_text)
            
            # Only update if text changed
            if new_text != original_text:
                # Update all paragraphs
                for para in text_frame.paragraphs:
                    para_text = para.text
                    if para_text:
                        # Round percentages in this paragraph
                        para_text_rounded = percentage_pattern.sub(round_percentage, para_text)
                        para_text_rounded = decimal_pattern.sub(round_decimal, para_text_rounded)
                        if para_text_rounded != para_text:
                            para.text = para_text_rounded
                            modified_count += 1
        
        if modified_count > 0 or skipped_count > 0:
            processed_count += 1
            print(f"  Slide {slide_num}: Rounded numbers in {modified_count} text box(es), skipped {skipped_count} data text box(es)")
    
    print(f"Number rounding complete: Processed {processed_count} slides")


def post_process_presentation(
    prs_path: str,
    slides_to_process: List[int],
    config: dict,
) -> None:
    """
    Main entry point for post-processing a presentation.
    
    This function:
    1. Loads the presentation
    2. Applies consistent formatting to all text boxes
    3. Ensures proper line breaks between points
    4. Saves the presentation
    
    Args:
        prs_path: Path to the PowerPoint file to process
        slides_to_process: List of slide numbers (1-indexed) to process
        config: Configuration dictionary
    """
    print(f"\n{'='*60}")
    print(f"POST-PROCESSING: Applying consistent formatting")
    print(f"{'='*60}")
    
    prs = Presentation(prs_path)
    
    # Apply consistent formatting
    apply_consistent_formatting(prs, slides_to_process, config)
    
    # Ensure line breaks between points
    ensure_line_breaks_between_points(prs, slides_to_process, config)
    
    # Round numbers to appropriate precision
    round_numbers_in_text(prs, slides_to_process, config)
    
    # Save the presentation
    prs.save(prs_path)
    print(f"\nPost-processing complete. Presentation saved to: {prs_path}")
