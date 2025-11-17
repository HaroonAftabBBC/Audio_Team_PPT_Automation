# import library
import io
import os
import re
import time
import string
from datetime import datetime
import pandas as pd
import streamlit as st
from collections import defaultdict
import pycountry
import streamlit.components.v1 as components
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_LABEL_POSITION

# ============= Helper functions =============

def set_header_from_row(df, header_row):
    """
    Set a specific row of a pandas DataFrame as the header and remove all rows above it.
    The index column is not included in the new header.
    """
    # Extract header row values (excluding the index)
    new_header = df.iloc[header_row].values

    # Assign new header
    df.columns = new_header

    # Drop all rows up to and including the header row
    df = df.iloc[header_row + 1:]

    # Reset the index
    df = df.reset_index(drop=True)

    # Clean column names
    df.columns = df.columns.astype(str).str.strip()

    return df

def update_ppt_text(prs, slide_number, shape_name, new_text, word_location=None):
    """
    Updates a specific text in a PowerPoint slide based on its name, 
    while preserving text formatting. It allows updating a specific word 
    while keeping the rest of the formatting intact.

    Parameters:
    - prs (Presentation): Loaded PowerPoint presentation object.
    - slide_number (int): Index of the slide (0-based).
    - shape_name (str): Name of the shape (from the selection pane).
    - new_text (any): The text that will replace the existing content.
    - word_location (int, optional): The position (0-based index) of the word to replace in the paragraph. If None, the entire text is replaced.
    """

    # Convert new_text to string if it's not already
    new_text = str(new_text)

    # Check if slide number is valid
    if slide_number >= len(prs.slides):
        print(f"Error: Slide {slide_number+1} does not exist.")
        return
    
    slide = prs.slides[slide_number]

    # Iterate through shapes on the slide
    for shape in slide.shapes:
        if shape.name == shape_name and shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                if word_location is None:  # Replace entire text while keeping formatting
                    if paragraph.runs:
                        paragraph.runs[0].text = new_text  # Update only the first run
                        for run in paragraph.runs[1:]:
                            run.text = ""  # Clear other runs to prevent duplication
                    else:
                        paragraph.text = new_text  # If no runs exist, set paragraph text directly
                    
                    return
                else:
                    # Replace only the specified word while keeping formatting
                    words = []
                    run_word_map = []  # Mapping words to their corresponding run indexes

                    # Extract words and map them to their runs
                    for run_idx, run in enumerate(paragraph.runs):
                        run_words = run.text.split()
                        words.extend(run_words)
                        run_word_map.extend([run_idx] * len(run_words))  # Map words to run index

                    if 0 <= word_location < len(words):
                        # Identify the run index where the target word is located
                        target_run_idx = run_word_map[word_location]

                        # Identify the position within that specific run
                        word_count = 0
                        for run in paragraph.runs[:target_run_idx + 1]:  # Count words before target run
                            word_count += len(run.text.split())
                        
                        word_index_in_run = word_location - (word_count - len(paragraph.runs[target_run_idx].text.split()))

                        # Modify the specific word within the target run
                        run = paragraph.runs[target_run_idx]
                        run_words = run.text.split()

                        if 0 <= word_index_in_run < len(run_words):  # Ensure index is valid
                            run_words[word_index_in_run] = new_text
                            run.text = " ".join(run_words)  # Rebuild the run text with the updated word

                            #print(f"Updated word at position {word_location+1} in shape '{shape_name}' on slide {slide_number+1} with '{new_text}'")
                            return

    print(f"Error: Shape '{shape_name}' not found on slide {slide_number+1}'")

def update_line_graph(prs, slide_number, chart_name, x_values, y_values):
    """
    Update a multi-series line chart while preserving formatting and legend.
    Automatically formats the Y-axis tick labels to K or M based on data scale.
    """

    # --- locate slide & chart ---
    if slide_number < 0 or slide_number >= len(prs.slides):
        print(f"Error: Slide {slide_number+1} does not exist.")
        return
    slide = prs.slides[slide_number]

    target_shape = None
    for shape in slide.shapes:
        if shape.name == chart_name and getattr(shape, "has_chart", False):
            target_shape = shape
            break
    if target_shape is None:
        print(f"Error: Chart '{chart_name}' not found on slide {slide_number+1}")
        return

    chart = target_shape.chart
    existing_series = list(chart.series)
    existing_names = [s.name if s.name else f"Series {i+1}" for i, s in enumerate(existing_series)]

    # --- normalize y_values lookup by existing series name ---
    def get_vals_for_name(name, idx):
        if isinstance(y_values, dict):
            return y_values.get(name, None)
        if (isinstance(y_values, list) and y_values and isinstance(y_values[0], tuple) and len(y_values[0]) == 2):
            for nm, vals in y_values:
                if nm == name:
                    return vals
            return y_values[idx][1] if idx < len(y_values) else None
        if isinstance(y_values, list) and all(isinstance(v, (list, tuple)) for v in y_values):
            return y_values[idx] if idx < len(y_values) else None
        raise TypeError("y_values must be dict[name->values], list[(name, values)], or list[list].")

    # --- validate lengths & collect warnings ---
    if not isinstance(x_values, (list, tuple)) or not x_values:
        print("Error: x_values must be a non-empty list/tuple.")
        return

    missing, to_update = [], []
    for i, name in enumerate(existing_names):
        vals = get_vals_for_name(name, i)
        if vals is None:
            missing.append(name); continue
        if len(vals) != len(x_values):
            print(f"Error: Series '{name}' has {len(vals)} values, but x_values has {len(x_values)}.")
            return
        to_update.append((name, list(vals)))

    provided_names = set(y_values.keys()) if isinstance(y_values, dict) else (
        {nm for nm, _ in y_values} if (isinstance(y_values, list) and y_values and isinstance(y_values[0], tuple)) else set()
    )
    extra = sorted(list(provided_names - set(existing_names))) if provided_names else []

    if missing:
        print(f"Note: The following chart series were not updated because no data was provided: {', '.join(missing)}")
    if extra:
        print(f"Note: Ignoring data for non-existent series in the chart: {', '.join(extra)}")
    if not to_update:
        print("Nothing to update: no provided series matched existing chart series.")
        return

    # --- build new chart data using ONLY existing series (preserves formatting) ---
    chart_data = CategoryChartData()
    chart_data.categories = list(x_values)
    for name, vals in to_update:
        chart_data.add_series(name, vals)

    # --- replace data (embedded charts only) ---
    try:
        chart.replace_data(chart_data)
    except ValueError as e:
        msg = str(e)
        if "target_part" in msg and "external" in msg:
            print(
                "This chart is linked to an external Excel workbook. "
                "Open the PPT, select the chart → Chart Design → Edit Data (embed) "
                "or File → Info → Edit Links to Files → Break Link. Save, then rerun."
            )
            return
        raise

    # --- choose axis unit (raw / K / M) based on max value ---
    all_vals = []
    for _, vals in to_update:
        all_vals.extend(v for v in vals if isinstance(v, (int, float)))
    if not all_vals:
        print("No numeric data to determine axis format."); return

    max_val = max(all_vals)
    if max_val >= 1_000_000:
        fmt = '0.0,,"M"'   # e.g., 1.2M
    elif max_val >= 1_000:
        fmt = '0,"K"'      # e.g., 350K
    else:
        fmt = '0'          # raw numbers

    # --- apply format to primary (and secondary, if present) VALUE axis tick labels ---
    def apply_axis_format(ax):
        if ax is None:
            return
        try:
            tl = ax.tick_labels
            # Important: unlink from source, then set number format
            tl.number_format_is_linked = False
            tl.number_format = fmt
        except Exception as err:
            print(f"Warning: Could not set axis tick label format: {err}")

    try:
        apply_axis_format(getattr(chart, "value_axis", None))
        # Some templates use a secondary value axis (combo / dual-axis)
        if getattr(chart, "has_secondary_value_axis", False):
            apply_axis_format(getattr(chart, "secondary_value_axis", None))
    except Exception as err:
        print(f"Warning: Axis formatting step encountered an issue: {err}")

def update_bar_with_mean(
    prs,
    slide_number,
    chart_name,
    x_values,
    y_values,
    pad_value=None,
    mean_series_name="Mean",
):
    """
    Updates a 1-series bar chart and (if present) a 'Mean' line series,
    then formats the Y-axis tick labels to K or M automatically.
    """

    # --- locate slide & chart ---
    if slide_number < 0 or slide_number >= len(prs.slides):
        print(f"Error: Slide {slide_number+1} does not exist.")
        return
    slide = prs.slides[slide_number]

    target_shape = None
    for shape in slide.shapes:
        if shape.name == chart_name and getattr(shape, "has_chart", False):
            target_shape = shape
            break
    if target_shape is None:
        print(f"Error: Chart '{chart_name}' not found on slide {slide_number+1}")
        return

    chart = target_shape.chart

    # --- gather existing series & names (preserve order for formatting/legend) ---
    existing_series = list(chart.series)
    if not existing_series:
        print("Error: Chart has no series.")
        return

    existing_names = [
        (s.name if s.name else f"Series {i+1}") for i, s in enumerate(existing_series)
    ]

    # Pick the primary (bar) series (first series that is NOT the mean series; fallback to 0)
    mean_lower = mean_series_name.strip().lower()
    bar_idx = next(
        (i for i, nm in enumerate(existing_names) if nm.strip().lower() != mean_lower),
        0,
    )
    bar_name = existing_names[bar_idx]

    # Does a Mean series exist?
    mean_idx = next(
        (i for i, nm in enumerate(existing_names) if nm.strip().lower() == mean_lower),
        None,
    )
    has_mean_series = mean_idx is not None

    # --- align y_values to categories (pad/truncate) ---
    if not isinstance(x_values, (list, tuple)) or not x_values:
        print("Error: x_values must be a non-empty list/tuple.")
        return

    cat_len = len(x_values)
    vals = list(y_values if isinstance(y_values, (list, tuple)) else [y_values])

    # If y_values is a scalar by mistake, expand; otherwise treat as list
    if len(vals) == 1 and cat_len > 1 and not isinstance(vals[0], (int, float, type(None))):
        pass  # user passed a nested list—do nothing

    # Flatten if nested single element
    if len(vals) == 1 and isinstance(vals[0], (list, tuple)):
        vals = list(vals[0])

    # Truncate/pad
    if len(vals) > cat_len:
        vals = vals[:cat_len]
        print(f"Note: Truncated extra values for '{bar_name}'.")
    if len(vals) < cat_len:
        vals = vals + [pad_value] * (cat_len - len(vals))
        print(f"Note: Padded missing values with {pad_value} for '{bar_name}'.")

    # Compute mean only from numeric values (ignore None)
    numeric_vals = [v for v in vals if isinstance(v, (int, float))]
    mean_val = (sum(numeric_vals) / len(numeric_vals)) if numeric_vals else None
    mean_vector = [mean_val] * cat_len if mean_val is not None else [pad_value] * cat_len

    # --- build new chart data using SAME names & order to preserve formatting ---
    chart_data = CategoryChartData()
    chart_data.categories = list(x_values)

    for i, nm in enumerate(existing_names):
        if i == bar_idx:
            chart_data.add_series(nm, vals)
        elif has_mean_series and i == mean_idx:
            chart_data.add_series(nm, mean_vector)
        else:
            chart_data.add_series(nm, [pad_value] * cat_len)

    # --- replace data (embedded charts only) ---
    try:
        chart.replace_data(chart_data)
    except ValueError as e:
        msg = str(e)
        if "target_part" in msg and "external" in msg:
            print(
                "This chart is linked to an external Excel workbook. "
                "Open PPT → select chart → Chart Design → Edit Data (to embed) "
                "or File → Info → Edit Links to Files → Break Link. Save and rerun."
            )
            return
        raise

    # --- Auto-format Y axis tick labels to K / M ---
    # Decide format from max of bar values (and mean, just in case)
    all_nums = [v for v in vals if isinstance(v, (int, float))]
    if mean_val is not None:
        all_nums.append(mean_val)
    if all_nums:
        max_val = max(all_nums)
        if max_val >= 1_000_000:
            fmt = '0.0,,"M"'   # e.g., 1.2M
        elif max_val >= 1_000:
            fmt = '0,"K"'      # e.g., 350K
        else:
            fmt = '0'
        # Apply to primary (and secondary) value axis tick labels
        def apply_axis_format(ax):
            if not ax:
                return
            try:
                tl = ax.tick_labels
                tl.number_format_is_linked = False  # critical: unlink from source
                tl.number_format = fmt
            except Exception as err:
                print(f"Warning: Could not set axis tick label format: {err}")

        apply_axis_format(getattr(chart, "value_axis", None))
        if getattr(chart, "has_secondary_value_axis", False):
            apply_axis_format(getattr(chart, "secondary_value_axis", None))
    else:
        print("Note: No numeric data found to determine axis format.")

    # --- combo handling note ---
    if not has_mean_series:
        print(
            f"Note: No '{mean_series_name}' series found. The bars were updated, "
            "but to show a mean *line*, add a series named exactly "
            f"'{mean_series_name}' in your template and set it to a Line chart type "
            "(combo chart). Then rerun this function to populate it."
        )

def update_donut_top5_with_remainder(
    prs,
    slide_number,
    chart_name,
    categories,
    values,
    us_keyword="US",
    us_rgb=RGBColor(0, 112, 192),  # blue for US
):
    """
    Update a donut chart to display the first 5 slices and collapse all others
    into a single 'remainder' slice that is blank (no label). If any of the
    visible slices contains `us_keyword` (case-insensitive), color it blue.

    Notes:
    - Preserves existing series count/order & number of points to keep formatting.
    - Legend: the remainder slice uses an empty category name "" to minimize
      visual clutter (legend entry becomes blank).
    """

    # --- locate slide & chart ---
    if slide_number < 0 or slide_number >= len(prs.slides):
        print(f"Error: Slide {slide_number+1} does not exist.")
        return
    slide = prs.slides[slide_number]

    target_shape = None
    for shape in slide.shapes:
        if shape.name == chart_name and getattr(shape, "has_chart", False):
            target_shape = shape
            break
    if target_shape is None:
        print(f"Error: Chart '{chart_name}' not found on slide {slide_number+1}")
        return

    chart = target_shape.chart

    existing_series = list(chart.series)
    if not existing_series:
        print("Error: Chart has no series.")
        return

    # Donut is typically single-series; still respect multi-series if present
    series_point_counts = [len(s.points) for s in existing_series]
    max_points = max(series_point_counts) if series_point_counts else 0
    if max_points == 0:
        print("Error: Chart series have no points.")
        return

    # --- normalize incoming data ---
    categories = list(categories or [])
    values = list(values or [])
    if len(values) < len(categories):
        values += [0] * (len(categories) - len(values))

    # --- compute top 5 and remainder ---
    k = min(5, len(categories), len(values))
    top_cats = categories[:k]
    top_vals = values[:k]

    total = sum(v for v in values if isinstance(v, (int, float)))
    top_sum = sum(v for v in top_vals if isinstance(v, (int, float)))
    remainder_val = max(total - top_sum, 0)

    # Categories for the chart: top 5 + one blank remainder, then pad to match template point count
    new_categories = top_cats + [""]  # remainder has empty label
    new_values = top_vals + [remainder_val]

    # If template has more points, keep length & formatting by padding with blanks/zeros
    if len(new_categories) < max_points:
        new_categories += [""] * (max_points - len(new_categories))
        new_values += [0] * (max_points - len(new_values))
    elif len(new_categories) > max_points:
        # If template has fewer points, truncate to fit (rare)
        new_categories = new_categories[:max_points]
        new_values = new_values[:max_points]

    # --- build chart data in SAME series order ---
    chart_data = CategoryChartData()
    chart_data.categories = new_categories

    for idx, s in enumerate(existing_series):
        name = s.name if s.name else f"Series {idx+1}"
        # Only first series carries the donut values; others (if any) get zeros
        vals = new_values if idx == 0 else [0] * max_points
        chart_data.add_series(name, vals)

    # --- replace data (embedded charts only) ---
    try:
        chart.replace_data(chart_data)
    except ValueError as e:
        msg = str(e)
        if "target_part" in msg and "external" in msg:
            print(
                "This chart is linked to an external Excel workbook. "
                "Open PPT → select chart → Chart Design → Edit Data (to embed) "
                "or File → Info → Edit Links to Files → Break Link. Save and rerun."
            )
            return
        raise

    # --- Styling tweaks after data replace ---
    try:
        series0 = chart.series[0]
        # Identify which index is the remainder (k-th position, 0-based)
        remainder_idx = min(k, max_points - 1)

        for i, (pt, cat, val) in enumerate(zip(series0.points, new_categories, new_values)):
            # Hide data label for remainder (blank slice)
            if i == remainder_idx:
                lbl = pt.data_label
                if lbl is not None:
                    lbl.show_category_name = False
                    lbl.show_value = False
                    lbl.show_percentage = False
                    lbl.show_series_name = False
                # Make remainder visually "empty" (as much as API allows)
                try:
                    # Background fill blends with chart area; if your chart area is white,
                    # this looks like an empty gap. Otherwise it inherits background.
                    pt.format.fill.background()
                    if pt.format.line:
                        pt.format.line.fill.background()
                except Exception:
                    # Fallback: set a neutral light color if background() is unsupported
                    from pptx.dml.color import RGBColor as _RGB
                    pt.format.fill.solid()
                    pt.format.fill.fore_color.rgb = _RGB(255, 255, 255)

            # Color the US slice blue (only for visible, non-remainder points)
            else:
                if cat and isinstance(val, (int, float)) and val > 0:
                    if us_keyword and us_keyword.lower() in str(cat).lower():
                        pt.format.fill.solid()
                        pt.format.fill.fore_color.rgb = us_rgb
                # Leave all other slices untouched to preserve template formatting

    except Exception:
        # If point-level styling isn't available for some reason, skip silently.
        pass

def update_stacked_bar_with_bottom_percent(
    prs,
    slide_number,
    chart_name,
    x_values,
    y_values,
    pad_value=0,
    percent_fmt="0%",
    decimals=0,  # change to 1 for "0.0%"
):
    """
    Update a 2-series stacked bar chart and place a percentage label on the BOTTOM stack
    for each category (bottom / (bottom + top)).
    Also auto-formats the Y-axis tick labels to K or M depending on data scale.
    """

    # --- locate slide & chart ---
    if slide_number < 0 or slide_number >= len(prs.slides):
        print(f"Error: Slide {slide_number+1} does not exist.")
        return
    slide = prs.slides[slide_number]

    target_shape = None
    for shape in slide.shapes:
        if shape.name == chart_name and getattr(shape, "has_chart", False):
            target_shape = shape
            break
    if target_shape is None:
        print(f"Error: Chart '{chart_name}' not found on slide {slide_number+1}")
        return

    chart = target_shape.chart
    existing_series = list(chart.series)
    if len(existing_series) < 2:
        print("Error: Chart must contain at least 2 series (stacked).")
        return

    existing_names = [s.name if s.name else f"Series {i+1}" for i, s in enumerate(existing_series)]
    existing_names_lc = [n.strip().lower() for n in existing_names]

    if not x_values:
        print("Error: x_values must be non-empty.")
        return
    cat_len = len(x_values)

    # --- normalize incoming y_values into (bottom_vals, top_vals) ---
    provided = {}
    if isinstance(y_values, dict):
        provided = {str(k).strip().lower(): list(v) for k, v in y_values.items()}
    elif isinstance(y_values, list) and y_values and isinstance(y_values[0], tuple) and len(y_values[0]) == 2:
        provided = {str(nm).strip().lower(): list(vals) for nm, vals in y_values}
    elif isinstance(y_values, list) and all(isinstance(v, (list, tuple)) for v in y_values):
        provided = {"__idx0__": list(y_values[0]) if len(y_values) > 0 else [],
                    "__idx1__": list(y_values[1]) if len(y_values) > 1 else []}
    else:
        print("Error: y_values must be dict, list of (name, values), or list of lists.")
        return

    # Decide which template series is "bottom" and "top"
    bottom_idx, top_idx = 0, 1
    bottom_name, top_name = existing_names[bottom_idx], existing_names[top_idx]
    bottom_key = bottom_name.strip().lower()
    top_key = top_name.strip().lower()

    def get_series_vals_for(idx, name_lower):
        if name_lower in provided:
            return provided[name_lower]
        if f"__idx{idx}__" in provided:
            return provided[f"__idx{idx}__"]
        if len(provided) == 2:
            keys = list(provided.keys())
            return provided[keys[idx]]
        return None

    bottom_vals = get_series_vals_for(bottom_idx, bottom_key)
    top_vals    = get_series_vals_for(top_idx,    top_key)

    
    if bottom_vals is None or top_vals is None:
        print("Warning: Could not match both series by name; using positional mapping where possible.")

    # --- align lengths (pad/truncate) ---
    def align(vals):
        if vals is None:
            vals = []
        vals = list(vals)
        if len(vals) < cat_len:
            vals = vals + [pad_value] * (cat_len - len(vals))
        elif len(vals) > cat_len:
            vals = vals[:cat_len]
        return vals

    bottom_vals = align(bottom_vals)
    top_vals    = align(top_vals)
    zeros       = [0] * cat_len

    # --- build chart data in SAME series order to preserve formatting ---
    chart_data = CategoryChartData()
    chart_data.categories = list(x_values)

    for i, nm in enumerate(existing_names):
        if i == bottom_idx:
            chart_data.add_series(nm, bottom_vals)
        elif i == top_idx:
            chart_data.add_series(nm, top_vals)
        else:
            chart_data.add_series(nm, zeros)

    # --- replace data (embedded charts only) ---
    try:
        chart.replace_data(chart_data)
    except ValueError as e:
        msg = str(e)
        if "target_part" in msg and "external" in msg:
            print(
                "This chart is linked to an external Excel workbook. "
                "Open PPT → select chart → Chart Design → Edit Data (to embed) "
                "or File → Info → Edit Links to Files → Break Link. Save and rerun."
            )
            return
        raise

    # --- write percentage labels on bottom stack ---
    try:
        for plot in chart.plots:
            try:
                plot.has_data_labels = True
            except Exception:
                pass

        series_bottom = chart.series[bottom_idx]
        fmt = "0%" if decimals == 0 else f"0.{''.join(['0']*decimals)}%"

        for pt, b, t in zip(series_bottom.points, bottom_vals, top_vals):
            b = b if isinstance(b, (int, float)) else 0
            t = t if isinstance(t, (int, float)) else 0
            total = b + t
            lbl = pt.data_label

            if total > 0:
                pct = b / total
                lbl.show_value = True
                lbl.show_series_name = False
                lbl.show_category_name = False
                lbl.show_percentage = False
                try:
                    lbl.number_format = fmt
                except Exception:
                    pass
                try:
                    lbl.text_frame.text = f"{pct:.{decimals}%}"
                except Exception:
                    try:
                        lbl._element.get_or_add_tx_rich()
                        lbl.text_frame.text = f"{pct:.{decimals}%}"
                    except Exception:
                        pass
                try:
                    lbl.position = XL_LABEL_POSITION.INSIDE_BASE
                except Exception:
                    pass
            else:
                lbl.show_value = False
                lbl.show_series_name = False
                lbl.show_category_name = False
                try:
                    lbl.text_frame.text = ""
                except Exception:
                    pass
    except Exception:
        pass

    # --- Auto-format Y-axis tick labels to K / M based on max total per category ---
    try:
        totals = []
        for b, t in zip(bottom_vals, top_vals):
            b = b if isinstance(b, (int, float)) else 0
            t = t if isinstance(t, (int, float)) else 0
            totals.append(b + t)
        totals = [v for v in totals if isinstance(v, (int, float))]
        if totals:
            max_total = max(totals)
            if max_total >= 1_000_000:
                axis_fmt = '0.0,,"M"'   # 1.2M
            elif max_total >= 1_000:
                axis_fmt = '0,"K"'      # 350K
            else:
                axis_fmt = '0'

            def apply_axis_format(ax):
                if not ax:
                    return
                try:
                    tl = ax.tick_labels
                    tl.number_format_is_linked = False  # unlink from source
                    tl.number_format = axis_fmt
                except Exception as err:
                    print(f"Warning: Could not set axis tick label format: {err}")

            apply_axis_format(getattr(chart, "value_axis", None))
            if getattr(chart, "has_secondary_value_axis", False):
                apply_axis_format(getattr(chart, "secondary_value_axis", None))
        else:
            print("Note: No totals to determine axis format.")
    except Exception as e:
        print(f"Warning: Axis formatting step encountered an issue: {e}")

# ============== Helper Functions for Slides =============

def build_y_values_slide2(df1: pd.DataFrame, df2: pd.DataFrame):
    # 1) Combine
    df = pd.concat([df1, df2], ignore_index=True)

    # 2) Standardize Month format
    df['Month'] = pd.to_datetime(df['Month'], errors='coerce')
    df = df.dropna(subset=['Month']).copy()

    # Normalize to first day of the month
    df['Month'] = df['Month'].dt.to_period('M').dt.to_timestamp()

    # Ensure Downloads is numeric
    df['Downloads'] = pd.to_numeric(df['Downloads'], errors='coerce')
    df = df.dropna(subset=['Downloads']).copy()

    # 3) Aggregate by month (sum if multiple entries per month)
    monthly = (
        df.groupby('Month', as_index=False)['Downloads']
          .sum()
          .sort_values('Month')
          .reset_index(drop=True)
    )

    # Add year & month index
    monthly['Year'] = monthly['Month'].dt.year.astype(str)
    monthly['MonthIdx'] = monthly['Month'].dt.month - 1  # 0..11

    # 4) Make values cumulative within each year
    monthly['CumDownloads'] = monthly.groupby('Year')['Downloads'].cumsum()

    # 5) Build y_values dict: {"YYYY": [m1..m12]} with cumulative numbers; missing months = None
    y_values = defaultdict(lambda: [None]*12)
    for _, row in monthly.iterrows():
        year = row['Year']
        mi = int(row['MonthIdx'])
        val = row['CumDownloads']
        if pd.notna(val) and float(val).is_integer():
            val = int(val)
        y_values[year][mi] = val

    return dict(sorted(y_values.items(), key=lambda kv: kv[0]))

def percent_change_last_two_slide2(data):
    try:
        keys = list(data.keys())
        previous_key = keys[-2]
        current_key = keys[-1]

        previous_list = data[previous_key]
        current_list = data[current_key]

        # find most recent non-None value in the current list
        recent_index = None
        for i in range(len(current_list) - 1, -1, -1):
            if current_list[i] is not None:
                recent_index = i
                break

        if recent_index is None:
            return "DATA NOT CORRECT FOR CALCULATION"

        current_value = current_list[recent_index]
        previous_value = previous_list[recent_index]

        return ((current_value - previous_value) / previous_value) * 100

    except:
        return "DATA NOT CORRECT FOR CALCULATION"

def country_to_alpha2_slide4(countries):
    """Convert a list of country names to ISO 2-letter codes.
    If a country is not found, keep its original name."""
    result = []
    for country in countries:
        try:
            match = pycountry.countries.lookup(country)
            result.append(match.alpha_2)
        except LookupError:
            # keep the name as-is if not found
            result.append(country)
    return result

# ============= Main Automation Function =============

def automate_ppt(prs, dfs, title, show_name, podcast_count):
    """
    User-defined function to automate PPT generation.
    """
    df_1 = set_header_from_row(dfs["File 1"], 0)
    df_2 = set_header_from_row(dfs["File 2"], 6)
    df_3 = set_header_from_row(dfs["File 3"], 8)
    df_4 = set_header_from_row(dfs["File 4"], 6)
    df_5 = set_header_from_row(dfs["File 5"], 9)

    ### Update Slide 1 ###
    update_ppt_text(prs, slide_number=0, shape_name="TextBox 5", new_text=title)

    ### Update Slide 2 ###
    x_values = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    y_values = build_y_values_slide2(df_1, df_2)
    update_line_graph(prs, 1, "Chart 1", x_values, y_values)
    perc_change = percent_change_last_two_slide2(y_values)
    new_text = f"{show_name} is tracking {'+' if perc_change > 0 else ''}{perc_change:.1f}% on cumulative downloads versus this point in the year prior."
    update_ppt_text(prs, 1, "Text Placeholder 1", new_text=new_text)

    ### Update Slide 3 ###
    df_3_sorted = df_3.sort_values('Published Date') # Sort by Published Date
    x_values = df_3_sorted['Episode Title'].tolist()
    y_values = df_3_sorted['Downloads'].tolist()
    if podcast_count != "All podcasts":
        count = int(podcast_count)
        x_values = x_values[-count:]
        y_values = y_values[-count:]
    update_bar_with_mean(prs, slide_number=2, chart_name="Chart 3", x_values=x_values, y_values=y_values, pad_value=None, mean_series_name="Mean")

    ### Update Slide 4 ###
    cats = df_4['Country'].tolist()
    cats_converted = country_to_alpha2_slide4(cats)
    vals = df_4['Downloads'].tolist()
    update_donut_top5_with_remainder(prs, slide_number=3, chart_name="Chart 9", categories=cats_converted, values=vals, us_keyword="US")

    ### Update Slide 5 ###
    df_5_subset = df_5[['Episode Title', 'Downloads']].copy()
    df_5_subset = df_5_subset.rename(columns={'Downloads': 'Downloads US'})
    merged_df = df_3.merge(df_5_subset, on='Episode Title', how='left')
    merged_df['Downloads US'] = merged_df['Downloads US'].fillna(0)
    x_values = merged_df['Episode Title'].tolist()
    y_values = {
        "Bottom": merged_df['Downloads US'].tolist(),
        "Top": merged_df['Downloads'].tolist(),
    }
    if podcast_count != "All podcasts":
        count = int(podcast_count)
        x_values = x_values[-count:]
        y_values = {
            "Bottom": y_values["Bottom"][-count:],
            "Top": y_values["Top"][-count:],
        }
    update_stacked_bar_with_bottom_percent(prs, slide_number=4, chart_name="Chart 2", x_values=x_values, y_values=y_values, pad_value=0)

    return prs

# ============= Streamlit App =============

import io
import os
import re
import time
from datetime import datetime

import pandas as pd
import streamlit as st

# Page setup 
st.set_page_config(page_title="Presentation Builder", layout="wide")

# --- CSS: clean native look for uploaders (no white bars, no upload-box) ---
st.markdown("""
<style>
/* Remove Streamlit's extra card layer */
.card, .stCard, [data-testid="stCard"] {
  display: none !important;
  visibility: hidden !important;
  height: 0 !important;
  margin: 0 !important;
  padding: 0 !important;
  background: transparent !important;
  box-shadow: none !important;
}

/* Clean up file uploader wrapper */
[data-testid="stFileUploader"] {
  margin: 0 !important;
  padding: 0 !important;
  background: transparent !important;
  box-shadow: none !important;
}

/* Remove empty label space when label_visibility='collapsed' */
[data-testid="stFileUploader"] label {
  display: none !important;
}

/* Dropzone styling */
[data-testid="stFileUploaderDropzone"] {
  background: transparent !important;
  border: 1px dashed rgba(49,51,63,0.25) !important;
  border-radius: 10px !important;
  box-shadow: none !important;
  min-height: 90px;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 10px !important;
  transition: border-color .15s ease, background-color .15s ease;
}
[data-testid="stFileUploaderDropzone"]:hover {
  border-color: rgba(99,102,241,0.6) !important;
  background: rgba(99,102,241,0.05) !important;
}

/* Subtle text color inside dropzone */
[data-testid="stFileUploaderDropzone"] * {
  color: #6b7280 !important;
  text-align: center;
}

/* Uploaded file pills */
[data-testid="stFileUploader"] ul {
  margin: 8px 0 0 0 !important;
}
[data-testid="stFileUploader"] li {
  margin: 4px 0 !important;
}
</style>
""", unsafe_allow_html=True)

# State 
if "dfs" not in st.session_state:
    st.session_state.dfs = {}  # store DataFrames by key
if "result_modal_open" not in st.session_state:
    st.session_state.result_modal_open = False
if "last_result" not in st.session_state:
    st.session_state.last_result = {"ok": None, "message": ""}
# store generated PPT in memory for download
if "generated_ppt_data" not in st.session_state:
    st.session_state.generated_ppt_data = None
if "generated_ppt_filename" not in st.session_state:
    st.session_state.generated_ppt_filename = None

# Header & Title
st.markdown(
    "<h1 style='text-align:center; margin-bottom:6px;'>Audio Team Growth Forum PowerPoint Automation</h1>",
    unsafe_allow_html=True
)

# --- Title + Show name + podcast count ---
col_title, col_show, col_podcasts = st.columns(3)
with col_title:
    title = st.text_input("Title of presentation", placeholder="e.g., Ex-UK, October 2025")
with col_show:
    show_name = st.text_input("Show name", placeholder="e.g., Radio 1 Breakfast Show")
with col_podcasts:
    podcast_options = [str(i) for i in range(1, 10+1)] + ["All podcasts"]
    podcast_selection = st.selectbox(
        "How many recent podcasts (in date order) should appear in the bar chart?",
        options=podcast_options,
        index=len(podcast_options) - 1  # default: All podcasts
    )

st.markdown("---")

# Upload Grid (3 rows × 2 cols) with subheadings
labels = [
    ("Template PowerPoint", 
     "Upload a PowerPoint template (.pptx).", 
     ["pptx"]),

    ("File 1", 
     "Historic Cumulative Monthly Downloads (Acast, up to October 2024)", 
     ["xlsx", "xls"]),

    ("File 2", 
     "Cumulative Monthly Downloads (Triton, from November 2024)", 
     ["xlsx", "xls"]),

    ("File 3", 
     "Episodes, 30-Day Ex-UK Downloads", 
     ["xlsx", "xls"]),

    ("File 4", 
     "Country Contribution", 
     ["xlsx", "xls"]),

    ("File 5", 
     "Episodes, 30-Day US Downloads", 
     ["xlsx", "xls"]),
]

uploaded = {}
rows = 3
cols_per_row = 2
idx = 0
for r in range(rows):
    cols = st.columns(cols_per_row, gap="large")
    for c in range(cols_per_row):
        if idx >= len(labels):
            break
        header, helptext, types = labels[idx]
        with cols[c]:
            st.markdown(f"#### {header}")
            st.markdown(
                "<div style='font-size:15px; font-weight:600; color:#a1a1a1; "
                "margin-top:-10px; margin-bottom:6px;'>{}</div>".format(helptext),
                unsafe_allow_html=True
            )
            uploaded[header] = st.file_uploader(
                label="",
                type=types,
                key=f"u_{idx}",
                label_visibility="collapsed",
                accept_multiple_files=False
            )
        idx += 1

st.markdown("---")

# Validation helper
def sanitize_filename(name: str) -> str:
    name = name.strip() or "Untitled"
    name = re.sub(r"[\\/*?\"<>|:#]", "-", name)
    name = re.sub(r"\s+", " ", name).strip()
    return name

def validate_inputs(title_str, show_name_str, files_dict):
    missing = []
    if not title_str.strip():
        missing.append("Title of presentation")
    if not show_name_str.strip():
        missing.append("Show name")
    if files_dict["Template PowerPoint"] is None:
        missing.append("Template PowerPoint (.pptx)")
    for i in range(1, 6):
        if files_dict[f"File {i}"] is None:
            missing.append(f"File {i} (.xlsx/.xls)")
    return missing

# Processing (single-sheet Excel)
def run_processing_and_save(title_str, show_name_str, podcast_count_str, files_dict, progress):
    """
    Reads all uploaded Excel files into st.session_state.dfs, loads the template
    as a python-pptx Presentation, and calls:
        automate_ppt(prs, dfs, title, show_name, podcast_count)

    Instead of saving to a server path, this stores the generated PPTX
    in st.session_state.generated_ppt_data for download via st.download_button.
    """
    excel_keys = [f"File {i}" for i in range(1, 6)]
    total_steps = 10
    step = 0

    def tick(n=1):
        nonlocal step
        step += n
        progress.progress(min(step / total_steps, 1.0))

    tick()

    # 1) Read Excel files
    try:
        for key in excel_keys:
            f = files_dict[key]
            if f is not None:
                try:
                    f.seek(0)
                except Exception:
                    pass
                st.session_state.dfs[key] = pd.read_excel(f)
            tick(1)
            time.sleep(0.03)
    except Exception as e:
        st.session_state.generated_ppt_data = None
        st.session_state.generated_ppt_filename = None
        return False, f"Error reading Excel files: {e}"

    # 2) Load PPTX template
    try:
        from pptx import Presentation
        tmpl = files_dict["Template PowerPoint"]
        try:
            tmpl.seek(0)
        except Exception:
            pass
        prs = Presentation(tmpl)
    except Exception as e:
        st.session_state.generated_ppt_data = None
        st.session_state.generated_ppt_filename = None
        return False, f"Error loading PowerPoint template: {e}"

    tick(2); time.sleep(0.05)

    # 3) Call automation function
    try:
        generated_prs = automate_ppt(
            prs=prs,
            dfs=st.session_state.dfs,
            title=title_str,
            show_name=show_name_str,
            podcast_count=podcast_count_str
        )

        # 4) Save output to memory instead of disk
        safe_title = sanitize_filename(title_str)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{safe_title} (generated {ts}).pptx"

        buffer = io.BytesIO()
        generated_prs.save(buffer)
        buffer.seek(0)
        ppt_bytes = buffer.getvalue()

        st.session_state.generated_ppt_data = ppt_bytes
        st.session_state.generated_ppt_filename = filename

        tick(2); time.sleep(0.05)

        return True, f"Presentation ready: {filename}"

    except Exception as e:
        st.session_state.generated_ppt_data = None
        st.session_state.generated_ppt_filename = None
        return False, f"automate_ppt failed: {e}"

# Run Button
run = st.button("Run", type="primary", use_container_width=True)

if run:
    missing = validate_inputs(title, show_name, uploaded)
    if missing:
        st.session_state.last_result = {
            "ok": False,
            "message": "Please provide the following:\n- " + "\n- ".join(missing)
        }
        st.session_state.result_modal_open = True
    else:
        progress = st.progress(0.0, text="Processing...")
        ok, message = run_processing_and_save(title, show_name, podcast_selection, uploaded, progress)
        progress.progress(1.0)
        st.session_state.last_result = {"ok": ok, "message": message}
        st.session_state.result_modal_open = True

# Modal result
def close_modal():
    st.session_state.result_modal_open = False

if st.session_state.result_modal_open:
    used_modal = False
    try:
        modal_ctx = st.modal("Processing result", key="result_modal")
        used_modal = True
    except Exception:
        try:
            modal_ctx = st.dialog("Processing result", key="result_dialog")
            used_modal = True
        except Exception:
            used_modal = False

    if used_modal:
        with modal_ctx:
            if st.session_state.last_result["ok"]:
                st.success("Everything is correct ✅")
                st.write(st.session_state.last_result["message"])

                # Download button inside modal
                if st.session_state.generated_ppt_data:
                    st.download_button(
                        label="Download PowerPoint",
                        data=st.session_state.generated_ppt_data,
                        file_name=st.session_state.generated_ppt_filename or "presentation.pptx",
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        use_container_width=True,
                    )

                st.balloons()
            else:
                st.error("Something went wrong ❌")
                st.write(st.session_state.last_result["message"])
            st.button("Close", on_click=close_modal)
    else:
        if st.session_state.last_result["ok"]:
            st.success(f"Everything is correct ✅\n\n{st.session_state.last_result['message']}")

            # Fallback download button (no modal support)
            if st.session_state.generated_ppt_data:
                st.download_button(
                    label="Download PowerPoint",
                    data=st.session_state.generated_ppt_data,
                    file_name=st.session_state.generated_ppt_filename or "presentation.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    use_container_width=True,
                )

        else:
            st.error(f"Something went wrong ❌\n\n{st.session_state.last_result['message']}")
        st.button("Dismiss", on_click=close_modal)

# Footer help
st.markdown("<hr>", unsafe_allow_html=True)
st.write("For more help, contact Haroon Aftab (haroon.aftab@bbc.com) or Jordan McDaid (jordan.mcdaid@bbc.com).")
