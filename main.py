"""
Entry point for the PowerPoint Automated Analysis Refiner.

High-level workflow (all functional modules, no classes):
1. Read configuration from a JSON file.
2. Load unfinished PowerPoint file.
3. For each slide index in the config:
   - Extract raw data context from the unfinished slide.
   - Call the LLM to generate new analysis text.
   - Inject the generated text into the unfinished slide's main analysis textbox.
4. Save a new refined PowerPoint file.
"""

from __future__ import annotations

import json
import os
import time
from copy import deepcopy
from typing import Any, Dict, List

from pptx import Presentation

from slide_context_extractor import extract_slide_context
from llm_client import generate_analysis_with_openai
from ppt_updater import update_analysis_text, update_slide_title, update_title_text, find_analysis_textbox


def load_config(path: str) -> Dict[str, Any]:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def _get_strategy_for_slide(
    config: Dict[str, Any],
    slide_index_1_based: int,
) -> Dict[str, Any]:
    """
    Derive the analysis textbox strategy for a specific slide.

    The config is expected to contain:
        "analysis_textbox_strategy": {
            "default": { ... },
            "overrides": { "2": { ... } }
        }
    """
    strategy_root = config.get("analysis_textbox_strategy", {})
    default_strategy = deepcopy(strategy_root.get("default", {}))
    overrides = strategy_root.get("overrides", {})
    slide_key = str(slide_index_1_based)
    slide_override = overrides.get(slide_key, {})

    if isinstance(slide_override, dict):
        default_strategy.update(slide_override)
    return default_strategy


def refine_presentation(
    *,
    unfinished_path: str,
    slides_to_process: List[int],
    llm_model: str,
    client: str | None,
    config: Dict[str, Any],
) -> str:
    """
    Perform the full refinement pipeline and return the output path.
    """
    unfinished_prs = Presentation(unfinished_path)

    # Derive output filename
    root, ext = os.path.splitext(unfinished_path)
    output_path = f"{root}_refined{ext or '.pptx'}"

    for slide_number in slides_to_process:
        # python-pptx uses zero-based indexing
        slide_idx = slide_number - 1
        if slide_idx < 0 or slide_idx >= len(unfinished_prs.slides):
            continue

        unfinished_slide = unfinished_prs.slides[slide_idx]

        # 1) Context extraction
        raw_context = extract_slide_context(unfinished_slide, client_name=client)

        # 2) LLM generation
        # Check if this slide should use brevity mode
        brevity_slides = config.get("brevity_slides", [10, 16, 21, 22, 34, 36, 40, 56])
        use_brevity = slide_number in brevity_slides

        slide_title_text, analysis_title_text, analysis_text = generate_analysis_with_openai(
            raw_data_context=raw_context,
            client=client,
            model=llm_model,
            brevity=use_brevity,
        )
        
        print(f"\nDEBUG: LLM generated for slide {slide_number}:")
        print(f"  slide_title_text: '{slide_title_text[:80] if slide_title_text else '(empty)'}'")
        print(f"  analysis_title_text: '{analysis_title_text[:80] if analysis_title_text else '(empty)'}'")
        print(f"  analysis_text length: {len(analysis_text) if analysis_text else 0} chars")

        # 3) PPT update
        strategy = _get_strategy_for_slide(config, slide_number)
        
        # First, find the analysis textbox (needed for title placement)
        from ppt_updater import find_analysis_textbox, update_title_text
        analysis_textbox = find_analysis_textbox(
            unfinished_slide,
            strategy=strategy,
        )
        
        # Update main slide title
        if slide_title_text:
            update_slide_title(
                slide=unfinished_slide,
                title_text=slide_title_text,
            )
        
        # Update analysis title textbox
        title_shape_for_validation = None  # Initialize for use in analysis textbox validation
        if analysis_title_text:
            # Check config for slide-specific title shape index override
            # For slide 10, we know the orange header is at index 8
            title_shape_index = None
            strategy_root = config.get("analysis_textbox_strategy", {})
            overrides = strategy_root.get("overrides", {})
            slide_key = str(slide_number)
            slide_override = overrides.get(slide_key, {})
            
            # Check if there's a title_shape_index specified in config
            if isinstance(slide_override, dict) and "title_shape_index" in slide_override:
                title_shape_index = slide_override["title_shape_index"]
                print(f"DEBUG: For slide {slide_number}, using configured shape index {title_shape_index}")
            elif slide_number == 10:
                # Default for slide 10 (backward compatibility)
                title_shape_index = 8
                print(f"DEBUG: For slide {slide_number}, using default shape index {title_shape_index}")
            
            if title_shape_index is not None:
                print(f"DEBUG: analysis_title_text='{analysis_title_text}'")
            
            title_updated = update_title_text(
                slide=unfinished_slide,
                title_text=analysis_title_text,
                analysis_textbox=analysis_textbox,
                shape_index_override=title_shape_index,
            )
            print(f"DEBUG: update_title_text returned {title_updated} for slide {slide_number}")
            
            # Capture the title shape for validation (to ensure analysis textbox is different)
            if title_shape_index is not None and len(unfinished_slide.shapes) > title_shape_index:
                title_shape_for_validation = unfinished_slide.shapes[title_shape_index]
                shape_text = title_shape_for_validation.text if hasattr(title_shape_for_validation, 'text') else ''
                print(f"DEBUG: After update, shape {title_shape_index} text='{shape_text[:50]}'")
            elif not title_updated:
                print(f"Warning: Could not find or update title textbox for slide {slide_number}")
        
        # Update analysis textbox (exclude analysis title to prevent it from appearing as first bullet)
        # Also exclude the title without markdown formatting for more aggressive matching
        exclude_title_variants = [analysis_title_text]
        if analysis_title_text:
            # Add variant without markdown
            exclude_title_variants.append(analysis_title_text.replace("**", "").strip())
            # Add variant with colon removed
            exclude_title_variants.append(analysis_title_text.replace("**", "").replace(":", "").strip())
        
        # Determine if this slide should use append mode (slides 12, 13, 23, 27)
        append_mode = slide_number in [12, 13, 23, 27]

        # In append mode we keep the existing analysis and only add a *short*
        # supplementary block. To avoid overfilling the textbox, truncate the
        # generated analysis to at most a couple of bullet paragraphs.
        if analysis_text:
            # Remove internal helper markers the LLM sometimes leaves in.
            for marker in ["[OBSERVATION]", "[IMPLIKATION]", "[STRATEGISK INSIGHT]"]:
                analysis_text = analysis_text.replace(marker, "").strip()

            if append_mode:
                paragraphs = [p.strip() for p in analysis_text.split("\n\n") if p.strip()]
                max_paragraphs = 2
                if len(paragraphs) > max_paragraphs:
                    analysis_text = "\n\n".join(paragraphs[:max_paragraphs])
        
        updated = update_analysis_text(
            slide=unfinished_slide,
            new_text=analysis_text,
            strategy=strategy,
            exclude_title=analysis_title_text,  # Prevent title from appearing in analysis textbox
            append_mode=append_mode,
            title_shape=title_shape_for_validation,  # Pass title shape to validate it's different from analysis
        )
        # If update fails, we just skip; caller can inspect later if needed.
        
        # Save after each slide to preserve progress in case of errors
        try:
            unfinished_prs.save(output_path)
            print(f"[OK] Saved progress after slide {slide_number}")
        except Exception as e:
            print(f"Warning: Failed to save after slide {slide_number}: {e}")
        
        # Add a small delay between slides to avoid rate limits
        # This gives the API time to reset its token counter
        time.sleep(2)  # 2 second delay between slides

    # Final save (redundant but ensures everything is saved)
    unfinished_prs.save(output_path)
    
    # Post-processing: Apply consistent formatting to all text boxes
    print(f"\n{'='*60}")
    print("Starting post-processing for consistent formatting...")
    print(f"{'='*60}")
    from post_processor import post_process_presentation
    post_process_presentation(
        prs_path=output_path,
        slides_to_process=slides_to_process,
        config=config,
    )
    
    return output_path


def main() -> None:
    """
    CLI-style entry function.

    It expects a config file named 'config.json' in the current directory,
    unless overridden by the CONFIG_PATH environment variable.
    """
    config_path = os.environ.get("PPT_REFINER_CONFIG", "config.json")
    config = load_config(config_path)

    unfinished_path = config.get("unfinished_pptx", "pp_test.pptx")
    slides_to_process = config.get("slides_to_process", [])
    llm_model = config.get("llm_model", "gpt-4o-mini")
    client = config.get("client", None)

    if not slides_to_process:
        print("No slides_to_process specified in config; nothing to do.")
        return

    if client:
        print(f"Client focus: {client}")

    output_path = refine_presentation(
        unfinished_path=unfinished_path,
        slides_to_process=slides_to_process,
        llm_model=llm_model,
        client=client,
        config=config,
    )
    print(f"Refined presentation saved to: {output_path}")


if __name__ == "__main__":
    main()


