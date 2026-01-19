"""
Slide context extraction utilities for PowerPoint reports.

This module focuses on a single responsibility:
given a python-pptx ``Slide`` object, extract a clean textual
representation of all tabular and chart data for use in LLM prompts.

Usage example:

    from pptx import Presentation
    from slide_context_extractor import extract_slide_context

    prs = Presentation("unfinished.pptx")
    slide = prs.slides[1]  # zero-based index
    context_str = extract_slide_context(slide)
"""

from __future__ import annotations

import re
from typing import List, Tuple, Optional

from pptx.slide import Slide

from statistical_analyzer import (
    calculate_statistical_summary,
    calculate_percentile_rank,
    analyze_trend,
    generate_trend_insight,
)


def _get_slide_title(slide: Slide) -> str:
    """Return the slide title text, or an empty string if none."""
    if slide.shapes.title and slide.shapes.title.has_text_frame:
        return slide.shapes.title.text.strip()
    # Fallback: first text-containing shape
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            text = shape.text.strip()
            if text:
                return text
    return ""


def _extract_table_as_markdown(shape) -> str:
    """
    Convert a python-pptx table shape to a markdown-like table.

    This tries to use the first row as header if all cells in that row are non-empty.
    """
    table = shape.table
    rows = []
    for row in table.rows:
        row_text: List[str] = []
        for cell in row.cells:
            # Join all paragraphs in the cell
            cell_text = "\n".join(
                p.text.strip()
                for p in cell.text_frame.paragraphs
                if p.text and p.text.strip()
            )
            row_text.append(cell_text or "")
        rows.append(row_text)

    if not rows:
        return ""

    # Determine if first row can be treated as header
    header: List[str] = []
    body: List[List[str]] = []
    if all(col.strip() for col in rows[0]):
        header = rows[0]
        body = rows[1:]
    else:
        header = [f"Col {i+1}" for i in range(len(rows[0]))]
        body = rows

    # Build markdown table
    def _escape(val: str) -> str:
        return val.replace("|", "\\|").replace("\n", " / ")

    header_line = "| " + " | ".join(_escape(h) for h in header) + " |"
    separator_line = "| " + " | ".join("---" for _ in header) + " |"
    body_lines = [
        "| " + " | ".join(_escape(cell) for cell in row) + " |" for row in body
    ]
    return "\n".join([header_line, separator_line, *body_lines])


def _parse_percentage(value_str: str) -> float | None:
    """Try to parse a percentage value from a string (handles '51,6 %', '51.6%', etc.)."""
    if not value_str:
        return None
    # Remove % and spaces, replace comma with dot
    cleaned = value_str.replace("%", "").replace(" ", "").replace(",", ".")
    try:
        return float(cleaned)
    except (ValueError, AttributeError):
        return None


def _detect_time_series_column(headers: List[str]) -> Optional[int]:
    """
    Detect if any column header contains time/date information.
    Returns column index if found, None otherwise.
    """
    date_patterns = [
        r'\d{4}',  # Year: 2024, 2025
        r'\d{1,2}/\d{4}',  # Month/Year: 12/2024
        r'(januar|februar|marts|april|maj|juni|juli|august|september|oktober|november|december)',
        r'(Q[1-4])',  # Quarters
        r'(uge|week)\s*\d+',  # Weeks
        r'(202\d)',  # Years
    ]
    
    for i, header in enumerate(headers):
        header_lower = header.lower()
        if any(re.search(pattern, header_lower) for pattern in date_patterns):
            return i
    
    return None


def _calculate_table_insights(markdown_table: str, client_name: Optional[str] = None) -> List[str]:
    """
    Analyze a markdown table and calculate key insights:
    - Percentage changes
    - Comparisons between entities
    - Trends (enhanced with multi-period analysis)
    - Statistical comparisons (percentile rankings, benchmarks)
    """
    insights = []
    lines = markdown_table.split("\n")
    if len(lines) < 3:  # Need header, separator, and at least one data row
        return insights
    
    # Parse header
    header_line = lines[0]
    if "|" not in header_line:
        return insights
    
    headers = [h.strip() for h in header_line.split("|")[1:-1]]  # Skip first/last empty
    
    # Parse data rows
    data_rows = []
    for line in lines[2:]:  # Skip header and separator
        if "|" not in line:
            continue
        cells = [c.strip() for c in line.split("|")[1:-1]]
        if cells:
            data_rows.append(cells)
    
    if not data_rows or not headers:
        return insights
    
    # Look for percentage columns (typically last columns or columns with '%' in header)
    percentage_cols = []
    for i, header in enumerate(headers):
        if "%" in header.lower() or any("%" in row[i] if i < len(row) else False for row in data_rows):
            percentage_cols.append(i)
    
    if not percentage_cols:
        return insights
    
    # Try to identify entity column (usually first column)
    entity_col = 0
    
    # Detect if we have time series data (multiple time periods as columns)
    time_col = _detect_time_series_column(headers)
    
    # If we have time series data, analyze trends per entity
    if time_col is not None and len(percentage_cols) >= 2:
        # Time series analysis: each row is an entity, columns are time periods
        for row in data_rows:
            if entity_col < len(row):
                entity = row[entity_col]
                
                # Extract time series values for this entity
                entity_values = []
                for col_idx in percentage_cols:
                    if col_idx < len(row):
                        val = _parse_percentage(row[col_idx])
                        if val is not None:
                            entity_values.append(val)
                
                # Analyze trend if we have 3+ data points
                if len(entity_values) >= 3:
                    trend = analyze_trend(entity_values)
                    if trend:
                        insight = generate_trend_insight(entity, trend, entity_values)
                        insights.append(insight)
    
    # Cross-entity comparison (for single time period or latest period)
    # Use the last percentage column as the comparison point
    if percentage_cols:
        comparison_col = percentage_cols[-1]  # Use last column (usually latest period)
        
        # Compare values across rows (entities)
        values = []
        entities = []
        for row in data_rows:
            if comparison_col < len(row):
                val = _parse_percentage(row[comparison_col])
                if val is not None:
                    values.append(val)
                    if entity_col < len(row):
                        entities.append(row[entity_col])
        
        if len(values) >= 3:  # Need at least 3 for meaningful statistics
            # Calculate statistical summary
            stats = calculate_statistical_summary(values)
            if stats:
                # Find client value if client_name is provided
                client_value = None
                client_entity = None
                if client_name:
                    for i, entity in enumerate(entities):
                        if client_name.lower() in entity.lower():
                            client_value = values[i]
                            client_entity = entity
                            break
                
                # Generate statistical insights
                if client_value is not None:
                    percentile = calculate_percentile_rank(client_value, values)
                    insights.append(
                        f"KEY INSIGHT: {client_entity} ligger i {percentile:.0f}. percentil "
                        f"({client_value:.1f}% vs. gennemsnit {stats.mean:.1f}%)"
                    )
                    
                    if client_value > stats.median:
                        insights.append(
                            f"KEY INSIGHT: {client_entity} overgår medianen ({stats.median:.1f}%) "
                            f"med {client_value - stats.median:.1f} procentpoint"
                        )
                    elif client_value < stats.median:
                        insights.append(
                            f"KEY INSIGHT: {client_entity} ligger under medianen ({stats.median:.1f}%) "
                            f"med {stats.median - client_value:.1f} procentpoint"
                        )
        
        # Basic max/min comparison (keep for backward compatibility)
        if len(values) >= 2:
            max_val = max(values)
            min_val = min(values)
            max_idx = values.index(max_val)
            min_idx = values.index(min_val)
            
            if max_idx != min_idx:
                change = max_val - min_val
                if change > 0.1:  # Only report significant changes
                    insights.append(
                        f"KEY INSIGHT: {entities[max_idx] if max_idx < len(entities) else 'Entity'} har højeste værdi ({max_val:.1f}%), "
                        f"{entities[min_idx] if min_idx < len(entities) else 'Entity'} har laveste ({min_val:.1f}%) - forskel på {change:.1f} procentpoint"
                    )
        
        # Two-period comparison (if we have exactly 2 percentage columns and no time series detected)
        if len(percentage_cols) == 2 and time_col is None:
            col1, col2 = percentage_cols[0], percentage_cols[1]
            for row in data_rows:
                if col1 < len(row) and col2 < len(row):
                    val1 = _parse_percentage(row[col1])
                    val2 = _parse_percentage(row[col2])
                    if val1 is not None and val2 is not None:
                        entity = row[entity_col] if entity_col < len(row) else "Entity"
                        change_pp = val2 - val1
                        if abs(change_pp) > 0.1:
                            change_pct = (change_pp / val1 * 100) if val1 > 0 else 0
                            direction = "stigning" if change_pp > 0 else "fald"
                            insights.append(
                                f"KEY INSIGHT: {entity}: {direction} fra {val1:.1f}% til {val2:.1f}% "
                                f"({change_pp:+.1f} procentpoint, {abs(change_pct):.1f}% ændring)"
                            )
    
    return insights


def _extract_chart_data(shape) -> Tuple[str, List[str]]:
    """
    Extract structured data from a chart shape.

    Returns:
        chart_type: short description of chart type (e.g., 'COLUMN_CLUSTERED')
        lines: list of human-readable lines describing series/category/value data
    """
    chart = shape.chart
    chart_type = getattr(chart.chart_type, "name", str(chart.chart_type))

    lines: List[str] = []

    # Many chart types expose categories/series via chart.plots[0]
    try:
        plots = list(chart.plots)
    except Exception:
        plots = []

    for plot_index, plot in enumerate(plots):
        categories = []
        try:
            categories = list(plot.categories)
        except Exception:
            categories = []

        cat_labels = [getattr(c, "label", str(c)) for c in categories]

        for series in plot.series:
            series_name = series.name if hasattr(series, "name") else f"Series {series.index}"
            lines.append(f"Series: {series_name}")

            # Try to align points with categories if both exist
            try:
                values = list(series.values)
            except Exception:
                values = []

            if cat_labels and values and len(cat_labels) == len(values):
                for cat, val in zip(cat_labels, values):
                    lines.append(f"  - {cat}: {val}")
            else:
                for idx, val in enumerate(values):
                    lines.append(f"  - Point {idx + 1}: {val}")

    # Fallback if no plots/series extracted
    if not lines:
        try:
            # Some charts have chart_data with categories/series
            chart_data = chart.chart_data
            cat_labels = [str(c) for c in chart_data.categories]
            for series in chart_data.series:
                series_name = str(series.name)
                lines.append(f"Series: {series_name}")
                for cat, val in zip(cat_labels, series.values):
                    lines.append(f"  - {cat}: {val}")
        except Exception:
            lines.append("Chart data could not be fully extracted.")

    return chart_type, lines


def _extract_structured_text_data(shape) -> str | None:
    """
    Extract structured data from text boxes that contain rankings, lists, or other structured data.
    
    Returns a formatted string if structured data is found, None otherwise.
    """
    if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
        return None
    
    text = shape.text.strip()
    if not text or len(text) < 10:  # Skip very short text
        return None
    
    # Look for patterns that indicate structured data:
    # 1. Numbered lists with percentages: "1: Name (XX%) 2: Name (XX%)"
    # 2. Lists with colons and numbers
    # 3. Rankings or ordered data
    
    lines = []
    
    # Check if text contains numbered items with percentages (common pattern)
    # Pattern: "1: Name (XX%)" or "1. Name (XX%)" or "1) Name (XX%)"
    numbered_pattern = re.compile(r'(\d+)[:.)]\s*([^:()]+?)\s*\(([\d,.\s]+%)\)', re.IGNORECASE)
    matches = numbered_pattern.findall(text)
    
    if matches:
        lines.append("Ranked data:")
        for num, name, pct in matches:
            name_clean = name.strip()
            pct_clean = pct.strip()
            lines.append(f"  {num}. {name_clean}: {pct_clean}")
        return "\n".join(lines)
    
    # Check for other structured patterns (colon-separated data)
    if ':' in text and len(text) > 50:
        # Check if it looks like structured data (multiple lines or multiple colons)
        colon_count = text.count(':')
        if colon_count >= 3:  # Likely structured data
            # Try to split into meaningful chunks
            parts = text.split('\n')
            if len(parts) > 1:
                # Multi-line structured data
                lines.append("Structured text data:")
                for part in parts:
                    part = part.strip()
                    if part and len(part) > 5:
                        lines.append(f"  - {part}")
                if lines:
                    return "\n".join(lines)
            else:
                # Single line with multiple items
                # Try to split by common separators
                items = re.split(r'(\d+[:.)]\s*)', text)
                if len(items) > 3:
                    lines.append("Structured text data:")
                    current_item = ""
                    for item in items:
                        if re.match(r'^\d+[:.)]\s*', item):
                            if current_item:
                                lines.append(f"  - {current_item.strip()}")
                            current_item = item
                        else:
                            current_item += item
                    if current_item:
                        lines.append(f"  - {current_item.strip()}")
                    if len(lines) > 1:
                        return "\n".join(lines)
    
    return None


def _extract_descriptive_text(shape, seen_texts: set) -> str | None:
    """
    Extract descriptive/contextual text from text boxes that provide information about the slide.
    Skips very short text, titles, and placeholder text.
    
    Args:
        shape: The shape to extract text from
        seen_texts: Set of texts already seen (to avoid duplicates)
    """
    if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
        return None
    
    text = shape.text.strip()
    if not text:
        return None
    
    # Skip if we've already seen this text (avoid duplicates)
    if text in seen_texts:
        return None
    
    # Skip very short text (likely labels or placeholders)
    if len(text) < 20:
        return None
    
    # Skip if it's just a number (slide number)
    if text.isdigit():
        return None
    
    # Skip if it looks like a title (short, all caps, or has specific title patterns)
    if len(text) < 50 and (text.isupper() or (':' in text and len(text.split(':')) == 2)):
        return None
    
    # Check if it contains descriptive content (sentences, explanations)
    # Look for sentence patterns (periods, multiple words)
    if '.' in text or len(text.split()) > 10:
        # Check if it's descriptive (not just a list)
        if not re.match(r'^\d+[:.)]', text):  # Not starting with numbered list
            seen_texts.add(text)  # Mark as seen
            return text
    
    return None


def _calculate_structured_text_insights(structured_data: str) -> List[str]:
    """
    Calculate insights from structured text data (rankings with percentages).
    """
    insights = []
    
    # Look for ranked data with percentages
    # Pattern: "1. Name: XX%"
    ranked_pattern = re.compile(r'(\d+)\.\s*([^:]+?):\s*([\d,.\s]+%)', re.IGNORECASE)
    matches = ranked_pattern.findall(structured_data)
    
    if len(matches) >= 2:
        # Extract all values
        rankings = []
        for num, name, pct_str in matches:
            pct = _parse_percentage(pct_str)
            if pct is not None:
                rankings.append((int(num), name.strip(), pct))
        
        if len(rankings) >= 2:
            # Find highest and lowest
            highest = max(rankings, key=lambda x: x[2])
            lowest = min(rankings, key=lambda x: x[2])
            
            if highest[2] != lowest[2]:
                diff = highest[2] - lowest[2]
                insights.append(
                    f"KEY INSIGHT: {highest[1]} har højeste værdi ({highest[2]:.1f}%), "
                    f"{lowest[1]} har laveste ({lowest[2]:.1f}%) - forskel på {diff:.1f} procentpoint"
                )
            
            # If we have top 3, note them
            if len(rankings) >= 3:
                top3 = sorted(rankings, key=lambda x: x[2], reverse=True)[:3]
                top3_names = ", ".join(f"{name} ({pct:.1f}%)" for _, name, pct in top3)
                insights.append(f"KEY INSIGHT: Top 3: {top3_names}")
    
    return insights


def extract_slide_context(slide: Slide, include_insights: bool = True, client_name: Optional[str] = None, blocked_shape_indices: Optional[List[int]] = None) -> str:
    """
    Extract all relevant data context from a slide into a clean string.

    The output is optimized for inclusion in an LLM prompt and includes:
    - Slide title (if available)
    - All tables as markdown-like tables
    - All charts as structured series/category/value listings
    - Structured data from text boxes (rankings, lists with percentages)
    - Descriptive/contextual text from text boxes
    - Key insights (calculated changes, comparisons) if include_insights=True
    
    Args:
        slide: The slide to extract context from
        include_insights: Whether to calculate and include key insights
        client_name: Optional client name for focused analysis
        blocked_shape_indices: Optional list of shape indices (0-based) to skip during extraction
    """
    title = _get_slide_title(slide)

    table_sections: List[str] = []
    chart_sections: List[str] = []
    structured_text_sections: List[str] = []
    descriptive_text_sections: List[str] = []
    insights: List[str] = []
    
    # Collect ALL ranked data from ALL structured text sections for combined insights
    all_ranked_data: List[Tuple[int, str, float]] = []  # (rank, name, percentage)

    table_idx = 1
    chart_idx = 1
    text_data_idx = 1
    seen_texts: set = set()  # Track seen texts to avoid duplicates
    
    # Note: blocked_shape_indices is kept for potential future use, but we DON'T skip
    # blocked shapes during extraction - we need them for context, we just won't modify them later

    for shape_idx, shape in enumerate(slide.shapes):
        # Tables
        if getattr(shape, "has_table", False) and shape.has_table:
            md = _extract_table_as_markdown(shape)
            if md:
                section = f"Table {table_idx}:\n{md}"
                table_sections.append(section)
                
                # Calculate insights from table
                if include_insights:
                    table_insights = _calculate_table_insights(md, client_name=client_name)
                    if table_insights:
                        insights.extend(table_insights)
                
                table_idx += 1
            continue  # Skip text extraction for table shapes

        # Charts
        if getattr(shape, "has_chart", False) and shape.has_chart:
            chart_type, lines = _extract_chart_data(shape)
            section_lines = [f"Chart {chart_idx} (type: {chart_type}):", *lines]
            chart_sections.append("\n".join(section_lines))
            chart_idx += 1
            continue  # Skip text extraction for chart shapes
        
        # GraphicFrame (maps, images) - note their presence
        if type(shape).__name__ == "GraphicFrame":
            # Could contain charts or images - try to extract if it's a chart
            if getattr(shape, "has_chart", False) and shape.has_chart:
                chart_type, lines = _extract_chart_data(shape)
                section_lines = [f"Chart {chart_idx} (type: {chart_type}):", *lines]
                chart_sections.append("\n".join(section_lines))
                chart_idx += 1
            else:
                # It's likely a map or image - note it
                descriptive_text_sections.append("Note: Slide contains a map or graphic visualization")
            continue

        # Text boxes - extract structured data or descriptive text
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            # Skip the slide title (we already have it)
            shape_text = shape.text.strip()
            if shape_text == title:
                continue
            
            # Try to extract structured data first
            structured_data = _extract_structured_text_data(shape)
            if structured_data:
                section = f"Structured text data {text_data_idx}:\n{structured_data}"
                structured_text_sections.append(section)
                
                # Extract ranked data for combined insights calculation
                if include_insights:
                    ranked_pattern = re.compile(r'(\d+)\.\s*([^:]+?):\s*([\d,.\s]+%)', re.IGNORECASE)
                    matches = ranked_pattern.findall(structured_data)
                    for num, name, pct_str in matches:
                        pct = _parse_percentage(pct_str)
                        if pct is not None:
                            all_ranked_data.append((int(num), name.strip(), pct))
                
                text_data_idx += 1
                seen_texts.add(shape_text)  # Mark as seen
                continue
            
            # Otherwise, try to extract descriptive text
            descriptive_text = _extract_descriptive_text(shape, seen_texts)
            if descriptive_text:
                descriptive_text_sections.append(descriptive_text)

    parts: List[str] = []
    if title:
        parts.append(f"Slide title: {title}")

    if table_sections:
        parts.append("Tables:\n" + "\n\n".join(table_sections))
    else:
        parts.append("Tables: None detected.")

    if chart_sections:
        parts.append("Charts:\n" + "\n\n".join(chart_sections))
    else:
        parts.append("Charts: None detected.")
    
    if structured_text_sections:
        parts.append("Structured text data:\n" + "\n\n".join(structured_text_sections))
    
    if descriptive_text_sections:
        parts.append("Descriptive/contextual text:\n" + "\n".join(descriptive_text_sections))

    # Calculate combined insights from ALL ranked data on the slide
    if include_insights and all_ranked_data:
        # Remove duplicates (same name and percentage) and sort by percentage
        unique_rankings = {}
        for rank, name, pct in all_ranked_data:
            key = (name, pct)
            if key not in unique_rankings or rank < unique_rankings[key][0]:
                unique_rankings[key] = (rank, name, pct)
        
        combined_rankings = list(unique_rankings.values())
        
        if len(combined_rankings) >= 2:
            # Sort by percentage to find actual highest and lowest
            sorted_by_value = sorted(combined_rankings, key=lambda x: x[2], reverse=True)
            highest = sorted_by_value[0]
            lowest = sorted_by_value[-1]
            
            if highest[2] != lowest[2]:
                diff = highest[2] - lowest[2]
                insights.append(
                    f"KEY INSIGHT: {highest[1]} har højeste værdi ({highest[2]:.1f}%), "
                    f"{lowest[1]} har laveste ({lowest[2]:.1f}%) - forskel på {diff:.1f} procentpoint"
                )
            
            # Top 3 and bottom 3
            if len(combined_rankings) >= 3:
                top3 = sorted_by_value[:3]
                top3_names = ", ".join(f"{name} ({pct:.1f}%)" for _, name, pct in top3)
                insights.append(f"KEY INSIGHT: Top 3: {top3_names}")
                
                if len(combined_rankings) >= 6:
                    bottom3 = sorted_by_value[-3:]
                    bottom3_names = ", ".join(f"{name} ({pct:.1f}%)" for _, name, pct in reversed(bottom3))
                    insights.append(f"KEY INSIGHT: Bottom 3: {bottom3_names}")

    # Add calculated insights at the end
    if include_insights and insights:
        parts.append("KEY INSIGHTS (calculated from data):\n" + "\n".join(insights))

    return "\n\n".join(parts).strip()


__all__ = ["extract_slide_context"]
