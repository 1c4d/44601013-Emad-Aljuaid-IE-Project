# -*- coding: utf-8 -*-
"""
Supplier Evaluation & Comparison - Weighted Scoring Model
نظام تقييم ومقارنة كفاءة الموردين بطريقة الأوزان المرجحة

* GUI  : tkinter (built-in)        * Files: csv (built-in)
* Core program: no external libraries required.
* Optional (only for these two features - a clear message appears if they are missing):
      pip install openpyxl     -> import Excel (.xlsx) files   (CSV import always works)
      pip install reportlab    -> export the PDF report
* Dark / Light theme and Arabic / English language can be switched from the top bar
  at any time, without restarting the program.
* Windows: install Python from python.org (with tcl/tk) and run:
        python supplier_evaluation.py

CSV columns / أعمدة الملف:
        name, unit_cost, lead_time_days, defect_rate_pct, on_time_pct
(header names are case/space-insensitive and common synonyms are accepted; the delimiter may be , or ; or Tab)

FILE MAP / هيكل الملف  (one file, clearly separated layers)
    1-3   text dictionary, settings, ready-made scenarios                       (data only)
    4     ENGINE - no widgets, can be imported and tested on its own:
          4.1 parsing & cleaning   4.2 CSV / Excel readers   4.3 calculation (evaluate)   4.4 "why #1 leads"
          4.5 helpers: number text, result cache + change tracking, background file-reading job
    4b    PDF report (optional reportlab)
    5     themes, fonts, settings file, Arabic display layer
    6-7   GUI: building blocks, main window (theme / font are applied in place; a language change rebuilds once)
"""

import csv
import datetime
import functools
import io
import base64
import itertools
import json
import math
import os
import queue
import re
import subprocess
import sys
import textwrap
import threading
import time
import zlib
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, filedialog, messagebox

# =====================================================================
# 1) Text dictionary  (قاموس النصوص: عربي / English)
#    Every user-visible text lives here. tr("key", name=value) returns the text in the
#    current language and fills the {placeholders}. Add a language = add one more dict.
# =====================================================================
LANG = "en"                      # current language: "en" or "ar"

STRINGS = {
    "en": {
        # --- window ---
        "app_title": "Supplier Evaluation - Weighted Scoring Model",
        "card_title": "Supplier\nEvaluation",
        "subtitle": "Weighted Scoring Model",
        "sec_scenario": "SCENARIO", "sec_data": "DATA", "sec_weights": "WEIGHTS",
        "btn_load_scenario": "Load scenario", "btn_load_csv": "Import Excel / CSV...",
        "btn_reset": "Reset to defaults", "btn_normalize": "Normalize to 1.0",
        "btn_calculate": "Calculate", "btn_compare": "Compare two suppliers",
        "btn_export": "Export CSV", "btn_add": "Add", "btn_delete": "Delete",
        "btn_swap": "Swap", "btn_close": "Close",
        "weights_hint": "Must add up to 1.0 (±0.001)",
        "sum_text": "Sum = {v}", "sum_invalid": "Sum = ?  (invalid number)",
        # --- settings bar ---
        "theme_label": "Theme", "lang_label": "Language",
        "font_label": "Font", "font_system": "System Default",
        "theme_light": "Light", "theme_dark": "Dark",
        "sig_footer": "Developed by Emad Aljuaid",
        "src_file": "Data source: {f} \u00b7 {n} suppliers \u00b7 {c} criteria",
        "src_scenario": "Data source: scenario \u201c{s}\u201d \u00b7 {n} suppliers \u00b7 {c} criteria",
        "src_manual": "Data source: manual entries \u00b7 {n} suppliers \u00b7 {c} criteria",
        "scn_from_file": "\u2014 Imported file, no scenario \u2014",
        "info_direction_title": "Benefit vs Cost",
        "info_direction_what": ("Every criterion is either a BENEFIT (higher is better, e.g. On-Time %) or a COST "
                                "(lower is better: Unit Cost, Lead Time, Defect Rate). RateVend sets this automatically "
                                "from what the criterion measures; use the switch under each weight to change it."),
        "info_direction_use": ("Criteria use different units, so each one is first converted to a 0-100 score. Benefit: "
                               "(x - min) / (max - min) x 100. Cost is REVERSED: (max - x) / (max - min) x 100, so the "
                               "cheapest / fastest / lowest-defect supplier gets 100 and the worst gets 0. After this a "
                               "higher score always means better, on every criterion, and the scores can be weighted and "
                               "added. Changing a switch makes the old results stale: press Calculate again."),
        "btn_dir_auto": "Restore automatic types", "status_dir_changed": "{c} is now a {d} criterion. Click Calculate to update the results.",
        "status_dir_auto": "Automatic Benefit / Cost types restored. Click Calculate to update the results.",
        "dir_word_cost": "Cost (lower is better)", "dir_word_benefit": "Benefit (higher is better)",
        "dq_ok": "\u2714 Data check: no issues found", "dq_head": "\u26a0 Data check:",
        "dq_few": "only {n} suppliers (3 or more recommended)", "dq_flat": "{c} is identical for all suppliers",
        "dq_zero": "{c} is 0 for {s}", "dq_outlier": "{c}: {s} looks extreme ({v})",
        "dq_dup": "{a} and {b} have identical values", "dq_more": "+{k} more",
        "cmp_card_title": "Quick comparison: #1 vs #2", "cmp_card_hint": "weight x score points per criterion",
        "cmp_head": "{a} {ta}  vs  {b} {tb}   \u2192   {gap} points", "cmp_col_crit": "Criterion",
        "cmp_col_pts": "Points (#1 - #2)",
        "charts_cmp_title": "Performance across criteria (0-100)",

        "charts_cmp_avg_tick": "average of all suppliers", "charts_cmp_with": "Compare #1 with:", "charts_cmp_avg": "All others (average)",
        "charts_cmp_avg_name": "Average of all others", "charts_cmp_delta": "gap",
        "charts_sc_title": "Cost vs Performance", "charts_sc_hint": "top-right = low cost & risk with strong performance",
        "charts_sc_x": "Cost & risk score: {k} \u2014 higher is better", "charts_sc_xs": "Cost & risk: {k} \u2192 better", "charts_sc_y": "Performance score: {k} \u2014 higher is better",
        "charts_sc_legend": "number = rank \u00b7 dot size = total score \u00b7 green = #1",





        "details_title": "Statistics & formulas", "details_hint": "optional - click to show / hide",
        "formulas_title": "Formulas used",
        "card_why": "Why is #1 ahead?", "card_why_hint": "weight × score, vs 2nd place",
        "why_head": "{a} leads {b} by {d} points. Biggest driver: {c} (+{g} pts).",
        "why_head_tie": "{a} and {b} are tied on the final score ({t}); their strengths cancel out.",
        "why_best_in": "{a} has the best score in {n} of {m} criteria: {c}.",
        "why_best_none": "{a} is not the top scorer in any single criterion - it wins by being well balanced.",
        "why_cost": "Its weakest point against {b}: {c} (-{g} pts), outweighed by the other criteria.",
        "why_col_points": "Points vs 2nd place",
        "info_why_title": "Why is #1 ahead?",
        "info_why_what": "A short explanation of the lead. For every criterion it shows how many weighted points (weight × score) the best supplier gains or loses against the runner-up. The numbers add up to the final score gap.",
        "info_why_use": "Shows whether the win is broad or depends on one criterion, what to defend in your decision, and which criterion the runner-up could use to catch up if you change the weights.",
        "rk_unit_cost": "Cost", "rk_lead_time_days": "Lead", "rk_defect_rate_pct": "Defect", "rk_on_time_pct": "On-Time",
        "btn_export_pdf": "Export PDF", "ft_data": "Excel / CSV files",
        "status_missing_lib": "Missing library: {pkg}",
        "status_pdf_done": "PDF report saved to {p}", "status_pdf_cancel": "PDF export cancelled.",
        "status_pdf_failed": "PDF export failed.",
        "mb_missing_title": "Missing library",
        "mb_missing_openpyxl": ("Reading Excel files needs the '{pkg}' library, which is not installed on this computer.\n\n"
                                "Install it from a terminal / Command Prompt:\n    pip install {pkg}\n\n"
                                "Alternative: save your sheet as CSV (File > Save As > CSV) and import the CSV file - "
                                "that needs no extra library."),
        "mb_missing_openpyxl_save": ("Saving Excel files needs the '{pkg}' library, which is not installed on this computer.\n\n"
                                     "Install it from a terminal / Command Prompt:\n    pip install {pkg}\n\n"
                                     "Alternative: use Export CSV - it needs no extra library and opens in Excel."),
        "mb_missing_reportlab": ("Creating PDF files needs the '{pkg}' library, which is not installed on this computer.\n\n"
                                 "Install it from a terminal / Command Prompt:\n    pip install {pkg}\n\n"
                                 "Everything else in the program (including CSV export) works without it."),
        "mb_pdf_fail_title": "PDF export failed",
        "mb_pdf_fail_text": ("The PDF could not be created:\n{e}\n\n"
                             "If the file is open in a PDF viewer, close it and try again."),
        "mb_pdf_ok_title": "PDF created",
        "mb_pdf_ok_text": "The report was saved successfully to:\n{p}\n\nOpen it to read or print it.",
        "mb_pdf_font_note": "\n\nNote: no Arabic-capable font was found on this computer, so the report was written in English.",
        "mb_pdf_font_sub": "\n\nNote: the font \"{a}\" cannot be used by the PDF library for this report, so \"{b}\" was used instead.",
        "err_bad_xlsx": "The file is not a valid Excel (.xlsx) workbook, or it is corrupted.",
        "err_xls": "The old .xls format is not supported. Open the file in Excel and save it as .xlsx or .csv.",
        "err_row": "Row {n}: {p}",
        "err_duplicate_row": "Row {n}: duplicate supplier name '{s}' (first seen on row {l}).",
        "pdf_title": "Supplier Evaluation Report", "pdf_generated": "Generated: {d}",
        "pdf_sec_summary": "Evaluation summary", "pdf_sec_weights": "Weights used",
        "pdf_sec_ranking": "Supplier ranking and scores (0-100)",
        "pdf_sec_stats": "Statistics (raw values)", "pdf_sec_method": "Method and formulas",
        "pdf_page": "Page {n}", "pdf_col_dir": "Direction", "pdf_col_weight": "Weight",
        "dir_cost": "Lower is better", "dir_benefit": "Higher is better",
        "info_what": "What is it?", "info_use": "Why is it useful?",
        "info_scenario_title": "Ready scenarios",
        "info_scenario_what": "Six ready-made demo scenarios (suppliers + suggested weights). Choose one and press Load scenario to fill the data and the weights instantly.",
        "info_scenario_use": "Use them if you just want to try the program: test the effect of the weights on the ranking and the results quickly, before you enter your own data or import your files. Adding suppliers, importing a file or editing the weights replaces them any time.",
        "info_csv_title": "Excel / CSV file",
        "info_csv_what": "Imports your own supplier list from an Excel (.xlsx) or CSV file with the columns: name, unit_cost, lead_time_days, defect_rate_pct, on_time_pct (plain numbers, e.g. 92 not 92%).",
        "info_csv_use": "Evaluate your real suppliers without typing. The file is checked first: empty or non-numeric cells are reported and nothing is changed. Excel needs the openpyxl library; CSV needs nothing extra.",
        "info_weights_title": "Weights",
        "info_weights_what": "How important each criterion is for you. The four weights must add up to 1.0 (±0.001).",
        "info_weights_use": "Your priorities decide the winner: a higher weight on quality favors low-defect suppliers. The green check tells you the weights are valid.",
        "info_suppliers_title": "Suppliers data",
        "info_suppliers_what": "The raw numbers of each supplier: unit cost, lead time, defect rate and on-time delivery. Add or delete rows here, or select a row and press Edit to change its values in place.",
        "info_suppliers_use": "Check the numbers before calculating: wrong inputs lead to a wrong decision.",
        "info_ranking_title": "Weighted score & ranking",
        "info_ranking_what": "Each criterion is converted to a 0-100 score, multiplied by its weight and summed into one final weighted score. Suppliers are sorted from best to worst.",
        "info_ranking_use": "Gives one comparable number per supplier, the best supplier and its lead over 2nd place, so you can justify the decision.",
        "info_stats_title": "Statistics",
        "info_stats_what": "Mean, minimum and maximum of the raw values of each criterion across all suppliers.",
        "info_stats_use": "Shows how wide the spread is and whether a supplier is better or worse than average. A tiny spread means that criterion hardly separates the suppliers.",
        "info_formulas_title": "Formulas",
        "info_formulas_what": "The equations behind the scores: min-max normalization (0-100) and the weighted sum.",
        "info_formulas_use": "Lets you verify any number by hand and explain the method in your report or presentation.",
        # --- dashboard ---
        "dash_sub": "Ranking, scores and statistics",
        "kpi_best": "BEST SUPPLIER", "kpi_best_sub": "Score {s} / 100",
        "kpi_lead": "GAP #1 vs #2", "kpi_lead_sub": "pts ahead of {n}", "kpi_tie_sub": "tied with {n}",
        "dir_tag_cost": "COST \u2193", "dir_tag_benefit": "BENEFIT \u2191",
        "dir_legend": "\u2193 COST: lower is better   \u2191 BENEFIT: higher is better   (automatic \u00b7 switch below)",
        "btn_export_xlsx": "Export Excel", "ft_xlsx": "Excel workbook",
        "tab_overview": "Overview", "tab_charts": "Expanded Charts", "tab_recs": "Recommendations",
        "status_tab_locked": "Click Calculate first - this tab opens when the results are ready.",
        "charts_stack_title": "Weighted score breakdown",

        "charts_heat_title": "Criteria scores by supplier", "charts_heat_hint": "0-100 score per criterion (greener = better)",
        "charts_top_note": "Showing the top {n} of {total} suppliers.",
        "recs_title": "Recommendations", "recs_hint": "generated from the current calculation",
        "recs_profiles_title": "Supplier profiles", "col_strength": "Strongest", "col_watch": "Watch-out",
        "pdf_sec_recs": "Recommendations",
        "profile_strong": "{crit} ({s})", "profile_watch": "{crit} {raw} ({d} vs avg)",
        "rec_leader": "{name} leads with {score}/100, {gap} points ahead of {second}.",
        "rec_narrow": "The gap is narrow (under {limit} points): treat the top two as close competitors.",
        "rec_tie": "{name} and {second} are tied for first place ({score}/100); the weights alone cannot separate them.",
        "rec_lbl_stable": "Stable", "rec_lbl_mid": "Moderately sensitive", "rec_lbl_sens": "Sensitive",
        "rec_up": "rises", "rec_down": "falls",
        "rec_sens": ("{label}: {name} stays #1 unless the weight of {crit} {dir} by about {pct}% ({w0} to {w1}); "
                     "then {challenger} would take the lead."),
        "rec_sens_none": "Very stable: no change of a single weight (the others rescaled) can displace {name}.",
        "rec_profile": ("{name} is strongest on {best} ({bs}/100) and weakest on {worst} ({ws}/100: {raw} "
                        "against an average of {avg})."),
        "rec_profile_clean": "{name} has no weak spot: every criterion scores {ws}/100 or more.",
        "rec_best_on": "Best {crit}: {name} ({raw}) - ranked #{rank} overall.",
        "rec_leader_best": "{name} is also the best supplier on: {crits}.",
        "rec_equal": "Criteria with identical values for all suppliers do not affect the ranking: {crits}.",
        "rec_action_ok": "Suggested next step: go ahead with {name} and keep {second} as the backup option.",
        "rec_action_check": ("Suggested next step: confirm the weights with the decision makers before choosing, and "
                             "consider a pilot order with both {name} and {second}."),
        "mb_shortcuts_title": "Keyboard shortcuts",
        "mb_shortcuts": ("F5  or  Ctrl+Enter\tCalculate\n"
                         "Ctrl+O\tImport Excel / CSV\n"
                         "Ctrl+S\tExport results as CSV\n"
                         "Ctrl+Shift+S\tExport results as Excel\n"
                         "Ctrl+P\tExport PDF report\n"
                         "Ctrl+M\tCompare two suppliers\n"
                         "Ctrl+1 / 2 / 3\tOverview / Expanded Charts / Recommendations tab\n"
                         "Ctrl+Shift+R\tReset everything (asks first)\n"
                         "F1\tThis list\n\n"
                         "Ctrl+A / C / V / X / Z and the other editing keys keep working inside the entry boxes."),
        "kpi_count": "SUPPLIERS EVALUATED", "kpi_count_sub": "suppliers compared",
        "kpi_avg": "AVERAGE SCORE", "kpi_avg_sub": "min {lo}  •  max {hi}",
        "card_rank": "Ranking & scores", "card_rank_hint": "each criterion scored 0-100",
        "card_sup": "Suppliers", "card_sup_hint": "↓ lower is better   ↑ higher is better",

        "col_rank": "#", "col_supplier": "Supplier", "col_total": "Total",
        "col_criterion": "Criterion", "col_mean": "Mean", "col_min": "Min", "col_max": "Max",
        "field_name": "Name",
        "formulas": ("Benefit: (x − min)/(max − min) × 100\n"
                     "Cost: (max − x)/(max − min) × 100\n"
                     "All equal → 100 for everyone\n"
                     "Weighted = Σ weight × score"),
        "note_equal": ("Note: {names} is identical for all suppliers, so it does not affect the "
                       "ranking (everyone scores {score} on it)."),
        # --- criteria ---
        "crit_unit_cost": "Unit Cost", "crit_lead_time_days": "Lead Time (days)",
        "crit_defect_rate_pct": "Defect Rate (%)", "crit_on_time_pct": "On-Time (%)",
        "short_unit_cost": "Unit Cost", "short_lead_time_days": "Lead Time",
        "short_defect_rate_pct": "Defect %", "short_on_time_pct": "On-Time %",
        # --- status bar ---
        "status_ready": "Ready. Step 1: add or import suppliers.  (F1: keyboard shortcuts)", "status_settings": "Settings updated.",
        "status_scenario": "Scenario loaded: {n}. Click Calculate to see the results.",
        "status_reset_cancel": "Reset cancelled.",
        "status_reset_done": "Everything was reset: no suppliers, default weights, no results, empty cache.",
        "btn_edit": "Edit", "btn_save": "Save changes", "btn_cancel": "Cancel",
        "edit_label": "Editing: {n}",
        "mb_edit_title": "Edit supplier", "mb_edit_select": "Select a supplier row in the table first, then press Edit.",


        "status_edit_saved_nocalc": "Supplier '{n}' updated. Click Calculate to refresh the results.",
        "status_edit_cancel": "Edit cancelled; nothing was changed.",
        "btn_reset_w": "Reset weights only",
        "status_reset_w": "Weights restored to the defaults (supplier data kept).",
        "status_reset_w_calc": "Weights restored to the defaults (supplier data kept). Click Calculate to update the results.",
        "empty_title": "No results yet",
        "empty_text": "No results yet \u2014 add or import suppliers, set weights, and click Calculate.",
        "stale_title": "Results need updating",
        "stale_text": "The suppliers or weights changed since the last calculation. Click Calculate to update the results.",
        "chk_suppliers": "Step 1 - Suppliers in the table: {n}",
        "chk_weights": "Step 2 - Weights sum: {v}",
        "chk_calc": "Step 3 - Click Calculate to see the results",
        "mb_calc_first_title": "Calculate first",
        "mb_calc_first_text": "There are no up-to-date results yet.\nClick Calculate first, then try again.",
        "status_added": "Supplier '{n}' added. Press Calculate to update results.",
        "status_deleted": "Supplier deleted. Press Calculate to update results.",
        "status_csv_rejected": "File rejected - see the error message.",
        "status_csv_loaded": "Loaded {n} suppliers from {p}. Click Calculate to see the results.",
        "status_normalized": "Weights normalized to sum 1.0.",
        "status_compare": "Comparison window opened.",
        "status_export_cancel": "Export cancelled.", "status_export_failed": "Export failed.",
        "status_export_done": "Results exported to {p}",
        # --- message boxes ---
        "mb_reset_title": "Reset to defaults",
        "mb_reset_text": ("Clear all suppliers, restore the default weights and return to the empty start screen?\n"
                          "Suppliers and weights you entered will be lost."),
        "mb_invalid_supplier": "Invalid supplier",
        "mb_dup_name": "this supplier name already exists.",
        "mb_delete_title": "Delete", "mb_delete_select": "Select a supplier row first.",
        "mb_csv_title": "File import error",
        "mb_csv_head": "The file was NOT loaded. Problems found:",
        "mb_csv_more": "… and {n} more problem(s).",
        "mb_csv_expected": ("Expected columns: Supplier, Unit Cost, Lead Time, Defect %, On-Time %\n"
                            "(common synonyms and any letter case are accepted; extra columns are ignored)."),
        "sheet_title": "Choose a sheet",
        "sheet_text": "This workbook has several sheets with supplier data.\nChoose the sheet to import:",
        "btn_ok": "OK",
        "status_import_cancel": "Import cancelled: no sheet was selected.",
        "mb_csv_open": "The file could not be opened:\n{e}",
        "mb_empty_title": "Empty supplier list",
        "mb_empty_text": ("The supplier list is empty.\n\nAdd suppliers manually, load a ready "
                          "scenario, or load a CSV file, then press Calculate."),
        "mb_few_title": "Not enough suppliers",
        "mb_few_text": "At least 2 suppliers are needed to compare.\nCurrently there is only {n}.",
        "mb_input_title": "Input error", "mb_weights_title": "Weights",
        "mb_w_empty": "The weight of '{k}' is empty.",
        "mb_w_invalid": "The weight of '{k}' is not a valid number: '{t}'.",
        "mb_w_negative": "Weights cannot be negative.",
        "mb_w_zero": "The sum of the weights must be greater than 0.",
        "mb_badw_title": "Invalid weights",
        "mb_badw_text": ("The weights must add up to 1.0 (tolerance ±{tol}).\n"
                         "Current sum = {total}.\n\n"
                         "Edit the weights, or press '{btn}' to fix them automatically."),
        "mb_export_fail_title": "Export failed",
        "mb_export_fail_text": ("The file could not be saved:\n{e}\n\n"
                                "If it is open in another program (e.g. Excel), close it and try again."),
        "mb_export_ok_title": "Export completed",
        "mb_export_ok_text": "Results were saved successfully to:\n{p}",
        "mb_cmp_title": "Compare", "mb_cmp_same": "Please choose two different suppliers.",
        # --- comparison window ---
        "cmp_title": "Compare two suppliers", "cmp_sup1": "Supplier 1", "cmp_sup2": "Supplier 2",
        "cmp_leads": "{a} leads by {d} points  ({ta} vs {tb})",
        "cmp_tie": "Tie: both suppliers have the same final score ({t})",
        "cmp_wins": "{a} is better in {na} criteria   |   {b} is better in {nb}{tie}",
        "cmp_tie_part": "   |   tie in {n}",
        "cmp_edge": "Biggest advantage of {n}: {c}  (+{g} points)",
        "cmp_equal": "The two suppliers are equal in every criterion.",
        "cmp_leg_a": "Supplier 1: {n} is better", "cmp_leg_b": "Supplier 2: {n} is better",
        "cmp_note": ("Score = unified 0-100   |   Weighted = weight × score "
                     "(points added to the final score)"),
        "cmp_raw1": "Raw 1", "cmp_raw2": "Raw 2", "cmp_sc1": "Score 1", "cmp_sc2": "Score 2",
        "cmp_weight": "Weight", "cmp_w1": "Weighted 1", "cmp_w2": "Weighted 2",
        "cmp_better": "Better", "cmp_final": "FINAL SCORE", "cmp_tie_word": "Tie",
        # --- data errors (engine) ---
        "err_name_empty": "the supplier name is empty.",
        "err_count": "expected {n} numeric values (supplier: {s}).",
        "err_cell_empty": "the value of '{k}' is empty (supplier: {s}).",
        "err_not_number": "'{t}' is not a number in '{k}' (supplier: {s}).",
        "err_not_finite": "'{t}' is not a valid number in '{k}' (supplier: {s}).",
        "err_negative": "'{k}' cannot be negative (supplier: {s}).",
        "err_pct_range": "'{k}' must be between 0 and 100 (supplier: {s}).",
        "err_unreadable": "The file could not be read as a text/CSV file.",
        "err_empty_file": "The file is empty (no header row found).",
        "err_missing_cols": "Missing required column(s): {c}",
        "err_found_cols": "Columns found in the file: {c}",
        "err_more": "Only the first {n} problems are listed; fix them and import again.",
        "status_calc_new": "Calculated {n} suppliers in {ms} ms.",
        "badge_winner": "#1 WINNER",
        "status_calc_same": "Results are already up to date - nothing was recalculated.",
        "status_calc_cache": "Same data and weights as a previous calculation - results restored, nothing recalculated.",
        "cache_none": "No results yet", "cache_up": "Results up to date",
        "cache_hit": "restored from cache, nothing recalculated",
        "cache_stale": "Inputs changed - click Calculate to update",
        "cache_empty": "cache empty", "cache_full": "cache: 1 result, reused {h}x",

        "pdf_sum_winner": "Winner: {name} ({score} / 100), {lead} points ahead of {second}",
        "pdf_sum_weights": "Weights: {w}", "pdf_sum_data": "Data: {n} suppliers \u00b7 {c} criteria",
        "pdf_sum_font": "Font: {f}", "pdf_sum_font_sub": "Font: {f} (used instead of {r}, which cannot be embedded)",
        "status_reading": "Reading {f} ...",
        "import_title": "Importing file",
        "import_rows": "{n} rows checked",
        "bars_top": "Showing the top {n} of {total} suppliers",
        "err_sheets_checked": "No sheet has all the required columns. Sheets checked: {s}",
        "err_required_cols": "Required columns: {c}",
        "err_line": "Line {n}: {p}",
        "err_duplicate": "Line {n}: duplicate supplier name '{s}' (first seen on line {l}).",
        "err_bad_csv": "The file is not a valid CSV file ({e}).",
        "err_no_rows": "The file has a header but no supplier rows.",
    },
    "ar": {
        "app_title": "تقييم الموردين - نموذج الأوزان المرجحة",
        "card_title": "تقييم\nالموردين",
        "subtitle": "نموذج الأوزان المرجَّحة",
        "sec_scenario": "السيناريو", "sec_data": "البيانات", "sec_weights": "الأوزان",
        "btn_load_scenario": "تحميل السيناريو", "btn_load_csv": "استيراد Excel / CSV...",
        "btn_reset": "إعادة الضبط الافتراضي", "btn_normalize": "اجعل المجموع 1.0",
        "btn_calculate": "احسب", "btn_compare": "مقارنة موردَين",
        "btn_export": "تصدير CSV", "btn_add": "إضافة", "btn_delete": "حذف",
        "btn_swap": "تبديل", "btn_close": "إغلاق",
        "weights_hint": "يجب أن يكون المجموع 1.0 بتفاوت 0.001",
        "sum_text": "المجموع = {v}", "sum_invalid": "المجموع = ؟  (رقم غير صالح)",
        "theme_label": "المظهر", "lang_label": "اللغة",
        "font_label": "الخط", "font_system": "خط النظام الافتراضي",
        "theme_light": "فاتح", "theme_dark": "داكن",
        "sig_footer": "Developed by Emad Aljuaid",
        "src_file": "المصدر: {f} \u00b7 {n} موردين \u00b7 {c} معايير",
        "src_scenario": "المصدر: السيناريو \u00ab{s}\u00bb \u00b7 {n} موردين \u00b7 {c} معايير",
        "src_manual": "المصدر: إدخال يدوي \u00b7 {n} موردين \u00b7 {c} معايير",
        "scn_from_file": "\u2014 ملف مستورد، بلا سيناريو \u2014",
        "info_direction_title": "منفعة أم تكلفة",
        "info_direction_what": ("كل معيار إما منفعة (الأعلى أفضل مثل الالتزام بالمواعيد) أو تكلفة (الأقل أفضل: التكلفة "
                                "وزمن التوريد ونسبة العيوب). يحدد البرنامج النوع تلقائياً حسب ما يقيسه المعيار، وتقدر "
                                "تغيّره بالمفتاح تحت كل وزن."),
        "info_direction_use": ("المعايير بوحدات مختلفة، فيُحوَّل كل معيار أولاً إلى درجة من 0 إلى 100. المنفعة: "
                               "(القيمة - الأدنى) / (الأعلى - الأدنى) × 100. أما التكلفة فتُعكس: (الأعلى - القيمة) / "
                               "(الأعلى - الأدنى) × 100، فيأخذ الأرخص والأسرع والأقل عيوباً 100 والأسوأ 0. بعدها تصير "
                               "الدرجة الأعلى أفضل دائماً في كل المعايير، ويمكن ضربها في الأوزان وجمعها. تغيير أي مفتاح "
                               "يجعل النتائج القديمة غير صالحة: اضغط احسب من جديد."),
        "btn_dir_auto": "استعادة الأنواع التلقائية", "status_dir_changed": "صار {c} معيار {d}. اضغط احسب لتحديث النتائج.",
        "status_dir_auto": "تمت استعادة أنواع المنفعة والتكلفة التلقائية. اضغط احسب لتحديث النتائج.",
        "dir_word_cost": "تكلفة (الأقل أفضل)", "dir_word_benefit": "منفعة (الأعلى أفضل)",
        "dq_ok": "\u2714 فحص البيانات: لا توجد ملاحظات", "dq_head": "\u26a0 فحص البيانات:",
        "dq_few": "عدد الموردين {n} فقط (يُفضّل 3 أو أكثر)", "dq_flat": "{c} متطابق عند كل الموردين",
        "dq_zero": "{c} يساوي 0 عند {s}", "dq_outlier": "{c}: قيمة {s} متطرفة ({v})",
        "dq_dup": "{a} و{b} لهما القيم نفسها", "dq_more": "و{k} أخرى",
        "cmp_card_title": "مقارنة سريعة: الأول مقابل الثاني", "cmp_card_hint": "نقاط الوزن × الدرجة لكل معيار",
        "cmp_head": "{a} {ta}  مقابل  {b} {tb}   \u2190   {gap} نقطة", "cmp_col_crit": "المعيار",
        "cmp_col_pts": "النقاط (الأول - الثاني)",
        "charts_cmp_title": "مقارنة الأداء عبر المعايير (0-100)",

        "charts_cmp_avg_tick": "متوسط كل الموردين", "charts_cmp_with": "قارن الأول مع:", "charts_cmp_avg": "كل الموردين الآخرين (المتوسط)",
        "charts_cmp_avg_name": "متوسط الموردين الآخرين", "charts_cmp_delta": "الفارق",
        "charts_sc_title": "التكلفة مقابل الأداء", "charts_sc_hint": "أعلى اليمين = تكلفة ومخاطر أقل مع أداء قوي",
        "charts_sc_x": "درجة التكلفة والمخاطر: {k} \u2014 الأعلى أفضل", "charts_sc_xs": "التكلفة والمخاطر: {k} \u2192 أفضل", "charts_sc_y": "درجة الأداء: {k} \u2014 الأعلى أفضل",
        "charts_sc_legend": "الرقم = الترتيب \u00b7 حجم النقطة = الدرجة الكلية \u00b7 الأخضر = الأول",





        "details_title": "الإحصائيات والمعادلات", "details_hint": "اختياري - اضغط للإظهار / الإخفاء",
        "formulas_title": "المعادلات المستخدمة",
        "card_why": "لماذا تصدّر المورد الأول؟", "card_why_hint": "الوزن × الدرجة، مقارنة بالثاني",
        "why_head": "{a} يتقدم على {b} بفارق {d} نقطة. أكبر عامل: {c} (+{g}).",
        "why_head_tie": "{a} و{b} متعادلان في الدرجة النهائية ({t})، ونقاط قوتهما تعادل بعضها.",
        "why_best_in": "{a} صاحب أفضل درجة في {n} من {m} معايير: {c}.",
        "why_best_none": "{a} ليس الأول في أي معيار منفرد - فوزه جاء من توازنه.",
        "why_cost": "أضعف نقطة له أمام {b}: {c} بنقص {g} نقطة، وعوّضتها بقية المعايير.",
        "why_col_points": "النقاط مقارنة بالثاني",
        "info_why_title": "لماذا تصدّر المورد الأول؟",
        "info_why_what": "شرح مختصر لسبب التقدّم. لكل معيار يوضح كم نقطة مرجحة (الوزن × الدرجة) كسبها أفضل مورد أو خسرها مقارنةً بالمورد الثاني. ومجموع الأرقام يساوي الفارق في الدرجة النهائية.",
        "info_why_use": "توضح هل الفوز واسع أو معتمد على معيار واحد، وما الذي تدافع عنه في قرارك، وأي معيار يقدر الثاني يلحق به لو غيّرت الأوزان.",
        "rk_unit_cost": "التكلفة", "rk_lead_time_days": "التوريد", "rk_defect_rate_pct": "العيوب", "rk_on_time_pct": "الالتزام",
        "btn_export_pdf": "تصدير PDF", "ft_data": "ملفات Excel / CSV",
        "status_missing_lib": "مكتبة ناقصة: {pkg}",
        "status_pdf_done": "تم حفظ تقرير PDF في {p}", "status_pdf_cancel": "تم إلغاء تصدير PDF.",
        "status_pdf_failed": "فشل تصدير PDF.",
        "mb_missing_title": "مكتبة ناقصة",
        "mb_missing_openpyxl": ("قراءة ملفات Excel تحتاج مكتبة '{pkg}' وهي غير مثبتة على هذا الجهاز.\n\n"
                                "ثبّتها من الطرفية / موجه الأوامر:\n    pip install {pkg}\n\n"
                                "البديل: احفظ ملفك بصيغة CSV (ملف > حفظ باسم > CSV) ثم استورد ملف CSV - "
                                "وهذا لا يحتاج أي مكتبة إضافية."),
        "mb_missing_openpyxl_save": ("حفظ ملفات Excel يحتاج مكتبة '{pkg}' وهي غير مثبتة على هذا الجهاز.\n\n"
                                     "ثبّتها من الطرفية / موجه الأوامر:\n    pip install {pkg}\n\n"
                                     "البديل: استخدم تصدير CSV - لا يحتاج أي مكتبة إضافية ويُفتح في Excel."),
        "mb_missing_reportlab": ("إنشاء ملفات PDF يحتاج مكتبة '{pkg}' وهي غير مثبتة على هذا الجهاز.\n\n"
                                 "ثبّتها من الطرفية / موجه الأوامر:\n    pip install {pkg}\n\n"
                                 "باقي البرنامج (ومنه تصدير CSV) يعمل بدونها."),
        "mb_pdf_fail_title": "فشل تصدير PDF",
        "mb_pdf_fail_text": ("تعذر إنشاء ملف PDF:\n{e}\n\n"
                             "إذا كان الملف مفتوحاً في قارئ PDF فأغلقه وأعد المحاولة."),
        "mb_pdf_ok_title": "تم إنشاء PDF",
        "mb_pdf_ok_text": "تم حفظ التقرير بنجاح في:\n{p}\n\nافتحه للقراءة أو الطباعة.",
        "mb_pdf_font_note": "\n\nملاحظة: لم يتم العثور على خط يدعم العربية في هذا الجهاز، لذلك كُتب التقرير بالإنجليزية.",
        "mb_pdf_font_sub": "\n\nملاحظة: تعذّر استخدام الخط \"{a}\" في مكتبة الـ PDF لهذا التقرير، لذلك استُخدم الخط \"{b}\" بدلاً منه.",
        "err_bad_xlsx": "الملف ليس مصنّف Excel (.xlsx) صالحاً، أو أنه تالف.",
        "err_xls": "صيغة .xls القديمة غير مدعومة. افتح الملف في Excel واحفظه بصيغة .xlsx أو .csv.",
        "err_row": "الصف {n}: {p}",
        "err_duplicate_row": "الصف {n}: اسم المورد '{s}' مكرر (ظهر أول مرة في الصف {l}).",
        "pdf_title": "تقرير تقييم الموردين", "pdf_generated": "تاريخ الإنشاء: {d}",
        "pdf_sec_summary": "ملخص التقييم", "pdf_sec_weights": "الأوزان المستخدمة",
        "pdf_sec_ranking": "ترتيب الموردين والدرجات (0-100)",
        "pdf_sec_stats": "الإحصائيات (القيم الخام)", "pdf_sec_method": "الطريقة والمعادلات",
        "pdf_page": "صفحة {n}", "pdf_col_dir": "الاتجاه", "pdf_col_weight": "الوزن",
        "dir_cost": "الأقل أفضل", "dir_benefit": "الأعلى أفضل",
        "info_what": "وش هذا؟", "info_use": "وش فايدته؟",
        "info_scenario_title": "الأمثلة الجاهزة",
        "info_scenario_what": "ستة سيناريوهات جاهزة للتجربة (موردون + أوزان مقترحة). اختر واحداً واضغط تحميل السيناريو لتتعبّأ البيانات والأوزان فوراً.",
        "info_scenario_use": "استخدمها إذا تبي تجرّب البرنامج: اختبر تأثير الأوزان على الترتيب والنتائج بسرعة قبل ما تدخل بياناتك أو ترفع ملفاتك. وتقدر تستبدلها في أي وقت بإضافة موردين أو استيراد ملف أو تعديل الأوزان.",
        "info_csv_title": "ملف Excel / CSV",
        "info_csv_what": "يستورد قائمة موردينك من ملف Excel (.xlsx) أو CSV بالأعمدة: name, unit_cost, lead_time_days, defect_rate_pct, on_time_pct (أرقام عادية، مثلاً 92 وليس 92%).",
        "info_csv_use": "تقيّم موردينك الحقيقيين بدون كتابة يدوية. الملف يُفحص أولاً: الخلايا الفارغة أو غير الرقمية تُبلَّغ ولا يتغير شيء. Excel يحتاج مكتبة openpyxl، وCSV ما يحتاج شيء إضافي.",
        "info_weights_title": "الأوزان",
        "info_weights_what": "أهمية كل معيار بالنسبة لك. لازم يكون مجموع الأوزان الأربعة 1.0 (±0.001).",
        "info_weights_use": "أولوياتك هي اللي تحدد الفائز: رفع وزن الجودة يفضّل الموردين الأقل عيوباً. علامة ✔ الخضراء تعني أن الأوزان صحيحة.",
        "info_suppliers_title": "بيانات الموردين",
        "info_suppliers_what": "الأرقام الخام لكل مورد: التكلفة وزمن التوريد ونسبة العيوب والالتزام بالمواعيد. تضيف أو تحذف صفوفاً من هنا، أو تحدد صفاً وتضغط تعديل لتغيير قيمه في مكانه.",
        "info_suppliers_use": "راجع الأرقام قبل الحساب: المدخلات الخاطئة تعطي قراراً خاطئاً.",
        "info_ranking_title": "الدرجة المرجحة والترتيب",
        "info_ranking_what": "كل معيار يتحول إلى درجة من 0 إلى 100، ثم تُضرب في وزنها وتُجمع في درجة مرجحة نهائية واحدة. يُرتَّب الموردون من الأفضل للأضعف.",
        "info_ranking_use": "تعطيك رقماً واحداً قابلاً للمقارنة لكل مورد، وأفضل مورد وفارقه عن المركز الثاني، فتقدر تبرر قرارك.",
        "info_stats_title": "الإحصائيات",
        "info_stats_what": "المتوسط والأدنى والأعلى للقيم الخام لكل معيار بين جميع الموردين.",
        "info_stats_use": "توضح مدى تباعد القيم وهل المورد أحسن أو أسوأ من المتوسط. التباعد الصغير يعني أن المعيار بالكاد يفرّق بين الموردين.",
        "info_formulas_title": "المعادلات",
        "info_formulas_what": "المعادلات خلف الدرجات: التوحيد من 0 إلى 100 (min-max) والمجموع المرجح.",
        "info_formulas_use": "تقدر تتحقق من أي رقم يدوياً وتشرح الطريقة في تقريرك أو عرضك.",
        "dash_sub": "الترتيب والدرجات والإحصائيات",
        "kpi_best": "أفضل مورد", "kpi_best_sub": "الدرجة {s} / 100",
        "kpi_lead": "الفارق عن الثاني", "kpi_lead_sub": "نقطة أمام {n}", "kpi_tie_sub": "تعادل مع {n}",
        "dir_tag_cost": "تكلفة \u2193", "dir_tag_benefit": "منفعة \u2191",
        "dir_legend": "\u2193 تكلفة: الأقل أفضل   \u2191 منفعة: الأعلى أفضل   (تلقائي \u00b7 غيّره بالمفتاح)",
        "btn_export_xlsx": "تصدير Excel", "ft_xlsx": "ملف Excel",
        "tab_overview": "نظرة عامة", "tab_charts": "الرسوم الموسّعة", "tab_recs": "التوصيات",
        "status_tab_locked": "اضغط احسب أولاً - يُفتح هذا التبويب عند جاهزية النتائج.",
        "charts_stack_title": "تفصيل الدرجة الموزونة",

        "charts_heat_title": "درجات المعايير لكل مورد", "charts_heat_hint": "درجة 0-100 لكل معيار (الأخضر أفضل)",
        "charts_top_note": "عرض أفضل {n} من {total} مورد.",
        "recs_title": "التوصيات", "recs_hint": "مولَّدة من الحساب الحالي",
        "recs_profiles_title": "ملف كل مورد", "col_strength": "نقطة القوة", "col_watch": "نقطة الانتباه",
        "pdf_sec_recs": "التوصيات",
        "profile_strong": "{crit} ({s})", "profile_watch": "{crit} {raw} ({d} عن المتوسط)",
        "rec_leader": "{name} في الصدارة بدرجة {score} من 100، متقدم بـ {gap} نقطة على {second}.",
        "rec_narrow": "الفارق ضيق (أقل من {limit} نقاط): اعتبر المتصدّرَين متنافسين متقاربين.",
        "rec_tie": "{name} و{second} متعادلان في المركز الأول ({score} من 100)؛ الأوزان وحدها لا تحسم الترتيب.",
        "rec_lbl_stable": "مستقر", "rec_lbl_mid": "حساسية متوسطة", "rec_lbl_sens": "حساس",
        "rec_up": "يرتفع", "rec_down": "ينخفض",
        "rec_sens": ("{label}: يبقى {name} في المركز الأول ما لم {dir} وزن {crit} بنحو {pct}% (من {w0} إلى {w1})؛ "
                     "وعندها يتصدر {challenger}."),
        "rec_sens_none": "مستقر جداً: لا يمكن لتغيير وزن واحد (مع إعادة توزيع الباقي) أن يُزيح {name} عن الصدارة.",
        "rec_profile": ("{name} الأقوى في {best} ({bs}/100) والأضعف في {worst} ({ws}/100: {raw} "
                        "مقابل متوسط {avg})."),
        "rec_profile_clean": "{name} بلا نقطة ضعف واضحة: كل المعايير {ws}/100 أو أعلى.",
        "rec_best_on": "الأفضل في {crit}: {name} ({raw}) - ترتيبه #{rank} إجمالاً.",
        "rec_leader_best": "{name} هو الأفضل أيضاً في: {crits}.",
        "rec_equal": "معايير متطابقة لجميع الموردين ولا تؤثر في الترتيب: {crits}.",
        "rec_action_ok": "الخطوة المقترحة: المضي مع {name} والإبقاء على {second} كخيار احتياطي.",
        "rec_action_check": ("الخطوة المقترحة: أكّد الأوزان مع أصحاب القرار قبل الاختيار، وفكّر في طلب تجريبي "
                             "مع {name} و{second}."),
        "mb_shortcuts_title": "اختصارات لوحة المفاتيح",
        "mb_shortcuts": ("F5 أو Ctrl+Enter\tاحسب\n"
                         "Ctrl+O\tاستيراد Excel / CSV\n"
                         "Ctrl+S\tتصدير النتائج CSV\n"
                         "Ctrl+Shift+S\tتصدير النتائج Excel\n"
                         "Ctrl+P\tتصدير تقرير PDF\n"
                         "Ctrl+M\tمقارنة موردين\n"
                         "Ctrl+1 / 2 / 3\tتبويب: نظرة عامة / الرسوم الموسّعة / التوصيات\n"
                         "Ctrl+Shift+R\tإعادة ضبط كل شيء (بعد تأكيد)\n"
                         "F1\tهذه القائمة\n\n"
                         "مفاتيح التحرير (Ctrl+A / C / V / X / Z وغيرها) تبقى تعمل داخل حقول الإدخال."),
        "kpi_count": "الموردون المُقيَّمون", "kpi_count_sub": "موردين تمت مقارنتهم",
        "kpi_avg": "متوسط الدرجات", "kpi_avg_sub": "الأدنى {lo}  •  الأعلى {hi}",
        "card_rank": "الترتيب والدرجات", "card_rank_hint": "كل معيار من 0 إلى 100",
        "card_sup": "الموردون", "card_sup_hint": "↓ الأقل أفضل   ↑ الأعلى أفضل",

        "col_rank": "#", "col_supplier": "المورد", "col_total": "الإجمالي",
        "col_criterion": "المعيار", "col_mean": "المتوسط", "col_min": "الأدنى", "col_max": "الأعلى",
        "field_name": "الاسم",
        "formulas": ("معيار المنفعة: (x − min)/(max − min) × 100\n"
                     "معيار التكلفة: (max − x)/(max − min) × 100\n"
                     "إذا تساوى الجميع ← 100 للجميع\n"
                     "المرجحة = Σ الوزن × الدرجة"),
        "note_equal": ("ملاحظة: {names} متطابق عند جميع الموردين، لذلك لا يؤثر على الترتيب "
                       "(يحصل الجميع على {score} فيه)."),
        "crit_unit_cost": "تكلفة الوحدة", "crit_lead_time_days": "زمن التوريد (أيام)",
        "crit_defect_rate_pct": "نسبة العيوب (%)", "crit_on_time_pct": "الالتزام بالمواعيد (%)",
        "short_unit_cost": "التكلفة", "short_lead_time_days": "زمن التوريد",
        "short_defect_rate_pct": "العيوب %", "short_on_time_pct": "الالتزام %",
        "status_ready": "جاهز. الخطوة الأولى: أضف الموردين أو استوردهم.  (F1: الاختصارات)", "status_settings": "تم تحديث الإعدادات.",
        "status_scenario": "تم تحميل السيناريو: {n}. اضغط احسب لعرض النتائج.",
        "status_reset_cancel": "تم إلغاء إعادة الضبط.",
        "status_reset_done": "تمت إعادة الضبط: لا موردين، أوزان افتراضية، لا نتائج، والكاش فارغ.",
        "btn_edit": "تعديل", "btn_save": "حفظ التعديل", "btn_cancel": "إلغاء",
        "edit_label": "تعديل: {n}",
        "mb_edit_title": "تعديل مورد", "mb_edit_select": "اختر صف المورد من الجدول أولاً ثم اضغط تعديل.",


        "status_edit_saved_nocalc": "تم تحديث المورد '{n}'. اضغط احسب لتحديث النتائج.",
        "status_edit_cancel": "تم إلغاء التعديل دون أي تغيير.",
        "btn_reset_w": "إعادة ضبط الأوزان فقط",
        "status_reset_w": "أُعيدت الأوزان إلى قيمها الافتراضية (بيانات الموردين كما هي).",
        "status_reset_w_calc": "أُعيدت الأوزان إلى قيمها الافتراضية (بيانات الموردين كما هي). اضغط احسب لتحديث النتائج.",
        "empty_title": "لا توجد نتائج بعد",
        "empty_text": "لا توجد نتائج بعد. أضف الموردين أو استوردهم، وحدّد الأوزان، ثم اضغط احسب.",
        "stale_title": "النتائج تحتاج إلى تحديث",
        "stale_text": "تغيّرت بيانات الموردين أو الأوزان منذ آخر حساب. اضغط احسب لتحديث النتائج.",
        "chk_suppliers": "الخطوة الأولى — الموردون في الجدول: {n}",
        "chk_weights": "الخطوة الثانية — مجموع الأوزان: {v}",
        "chk_calc": "الخطوة الثالثة — اضغط احسب لعرض النتائج",
        "mb_calc_first_title": "احسب أولاً",
        "mb_calc_first_text": "لا توجد نتائج محدّثة بعد.\nاضغط احسب أولاً ثم أعد المحاولة.",
        "status_added": "تمت إضافة المورد '{n}'. اضغط احسب لتحديث النتائج.",
        "status_deleted": "تم حذف المورد. اضغط احسب لتحديث النتائج.",
        "status_csv_rejected": "تم رفض الملف - راجع رسالة الخطأ.",
        "status_csv_loaded": "تم تحميل {n} موردين من {p}. اضغط احسب لعرض النتائج.",
        "status_normalized": "تم ضبط الأوزان ليصبح مجموعها 1.0.",
        "status_compare": "تم فتح نافذة المقارنة.",
        "status_export_cancel": "تم إلغاء التصدير.", "status_export_failed": "فشل التصدير.",
        "status_export_done": "تم تصدير النتائج إلى {p}",
        "mb_reset_title": "إعادة الضبط",
        "mb_reset_text": ("هل تريد مسح كل الموردين واستعادة الأوزان الافتراضية والعودة لشاشة البداية الفارغة؟\n"
                          "ستفقد الموردين والأوزان التي أدخلتها."),
        "mb_invalid_supplier": "مورد غير صالح",
        "mb_dup_name": "اسم المورد موجود مسبقاً.",
        "mb_delete_title": "حذف", "mb_delete_select": "اختر صف مورد أولاً.",
        "mb_csv_title": "خطأ في استيراد الملف",
        "mb_csv_head": "لم يتم تحميل الملف. المشاكل التي وُجدت:",
        "mb_csv_more": "… و{n} مشكلة أخرى.",
        "mb_csv_expected": ("الأعمدة المطلوبة: المورد، التكلفة، زمن التوريد، نسبة العيوب، نسبة الالتزام\n"
                            "(تُقبل المرادفات الشائعة وأي حالة أحرف، وتُتجاهل الأعمدة الإضافية)."),
        "sheet_title": "اختيار الورقة",
        "sheet_text": "يحتوي هذا الملف على عدة أوراق فيها بيانات موردين.\nاختر الورقة المراد استيرادها:",
        "btn_ok": "موافق",
        "status_import_cancel": "تم إلغاء الاستيراد: لم تُختر ورقة.",
        "mb_csv_open": "تعذر فتح الملف:\n{e}",
        "mb_empty_title": "قائمة الموردين فارغة",
        "mb_empty_text": ("قائمة الموردين فارغة.\n\nأضف موردين يدوياً أو حمّل مثالاً جاهزاً "
                          "أو ملف CSV، ثم اضغط احسب."),
        "mb_few_title": "عدد الموردين غير كافٍ",
        "mb_few_text": "يلزم موردان على الأقل للمقارنة.\nالموجود حالياً: {n}.",
        "mb_input_title": "خطأ في المدخلات", "mb_weights_title": "الأوزان",
        "mb_w_empty": "وزن '{k}' فارغ.",
        "mb_w_invalid": "وزن '{k}' ليس رقماً صالحاً: '{t}'.",
        "mb_w_negative": "لا يمكن أن تكون الأوزان سالبة.",
        "mb_w_zero": "يجب أن يكون مجموع الأوزان أكبر من صفر.",
        "mb_badw_title": "أوزان غير صحيحة",
        "mb_badw_text": ("يجب أن يساوي مجموع الأوزان 1.0 (السماحية ±{tol}).\n"
                         "المجموع الحالي = {total}.\n\n"
                         "عدّل الأوزان أو اضغط '{btn}' لتصحيحها تلقائياً."),
        "mb_export_fail_title": "فشل التصدير",
        "mb_export_fail_text": ("تعذر حفظ الملف:\n{e}\n\n"
                                "إذا كان الملف مفتوحاً في برنامج آخر (مثل Excel) فأغلقه وأعد المحاولة."),
        "mb_export_ok_title": "تم التصدير",
        "mb_export_ok_text": "تم حفظ النتائج بنجاح في:\n{p}",
        "mb_cmp_title": "مقارنة", "mb_cmp_same": "الرجاء اختيار موردَين مختلفين.",
        "cmp_title": "مقارنة موردَين", "cmp_sup1": "المورد 1", "cmp_sup2": "المورد 2",
        "cmp_leads": "{a} يتقدم بفارق {d} نقطة  ({ta} مقابل {tb})",
        "cmp_tie": "تعادل: للمورّدَين الدرجة النهائية نفسها ({t})",
        "cmp_wins": "{a} أفضل في {na} معايير   |   {b} أفضل في {nb}{tie}",
        "cmp_tie_part": "   |   تعادل في {n}",
        "cmp_edge": "أكبر ميزة لـ {n}: {c}  (+{g} نقطة)",
        "cmp_equal": "المورّدان متساويان في كل المعايير.",
        "cmp_leg_a": "المورد 1: {n} أفضل", "cmp_leg_b": "المورد 2: {n} أفضل",
        "cmp_note": ("الدرجة = موحّدة من 0 إلى 100   |   المرجحة = الوزن × الدرجة "
                     "(النقاط المضافة للدرجة النهائية)"),
        "cmp_raw1": "القيمة 1", "cmp_raw2": "القيمة 2", "cmp_sc1": "الدرجة 1", "cmp_sc2": "الدرجة 2",
        "cmp_weight": "الوزن", "cmp_w1": "المرجحة 1", "cmp_w2": "المرجحة 2",
        "cmp_better": "الأفضل", "cmp_final": "الدرجة النهائية", "cmp_tie_word": "تعادل",
        "err_name_empty": "اسم المورد فارغ.",
        "err_count": "المتوقع {n} قيم رقمية (المورد: {s}).",
        "err_cell_empty": "خانة '{k}' فارغة (المورد: {s}).",
        "err_not_number": "'{t}' ليست رقماً في '{k}' (المورد: {s}).",
        "err_not_finite": "'{t}' ليست رقماً صالحاً في '{k}' (المورد: {s}).",
        "err_negative": "'{k}' لا يمكن أن تكون سالبة (المورد: {s}).",
        "err_pct_range": "'{k}' يجب أن تكون بين 0 و100 (المورد: {s}).",
        "err_unreadable": "تعذرت قراءة الملف كملف نصي/CSV.",
        "err_empty_file": "الملف فارغ (لا يوجد سطر عناوين).",
        "err_missing_cols": "أعمدة مطلوبة ناقصة: {c}",
        "err_found_cols": "الأعمدة الموجودة في الملف: {c}",
        "err_more": "تم عرض أول {n} مشكلة فقط؛ أصلحها ثم أعد الاستيراد.",
        "status_calc_new": "تم حساب {n} مورد خلال {ms} م.ث.",
        "badge_winner": "الفائز #1",
        "status_calc_same": "النتائج محدّثة بالفعل - لم تتم إعادة الحساب.",
        "status_calc_cache": "البيانات والأوزان كما في حساب سابق - تمت استعادة النتائج دون إعادة حساب.",
        "cache_none": "لا نتائج بعد", "cache_up": "النتائج محدّثة",
        "cache_hit": "استُعيدت من الكاش دون إعادة حساب",
        "cache_stale": "تغيّرت المدخلات - اضغط احسب للتحديث",
        "cache_empty": "الكاش فارغ", "cache_full": "الكاش: نتيجة واحدة، أُعيد استخدامها {h} مرة",

        "pdf_sum_winner": "المورد الفائز: {name} ({score} / 100)، متقدم بـ {lead} نقطة على {second}",
        "pdf_sum_weights": "الأوزان: {w}", "pdf_sum_data": "البيانات: {n} موردين \u00b7 {c} معايير",
        "pdf_sum_font": "الخط: {f}", "pdf_sum_font_sub": "الخط: {f} (بدلاً من {r} لتعذّر تضمينه في التقرير)",
        "status_reading": "جارٍ قراءة {f} ...",
        "import_title": "استيراد ملف",
        "import_rows": "تم فحص {n} صف",
        "bars_top": "عرض أفضل {n} من أصل {total} مورد",
        "err_sheets_checked": "لا توجد ورقة تحتوي كل الأعمدة المطلوبة. الأوراق التي فُحصت: {s}",
        "err_required_cols": "الأعمدة المطلوبة: {c}",
        "err_line": "السطر {n}: {p}",
        "err_duplicate": "السطر {n}: اسم المورد '{s}' مكرر (ظهر أول مرة في السطر {l}).",
        "err_bad_csv": "الملف ليس ملف CSV صالحاً ({e}).",
        "err_no_rows": "الملف يحتوي على عناوين فقط بدون موردين.",
    },
}


def set_language(code):
    """Switch the current language ('en' or 'ar'). Unknown codes are ignored."""
    global LANG
    if code in STRINGS:
        LANG = code


def is_rtl():
    return LANG == "ar"


def list_sep(rtl=None):
    """Separator between listed items: the Arabic comma in Arabic text, otherwise ", "."""
    return "، " if (is_rtl() if rtl is None else rtl) else ", "


def gloss(key):
    """The same text in the OTHER language: shown small beside a term (English main + small Arabic, or the reverse)."""
    return STRINGS["en" if LANG == "ar" else "ar"].get(key, "")


def tr(_key, **kw):
    """Text for `_key` in the current language (falls back to English), with {placeholders} filled."""
    text = STRINGS[LANG].get(_key) or STRINGS["en"][_key]
    return text.format(**kw) if kw else text


# =====================================================================
# 2) Settings & criteria  (الإعدادات والمعايير)
#    "cost"    -> الأقل أفضل (lower is better)
#    "benefit" -> الأعلى أفضل (higher is better)
#    The displayed names of the criteria come from the dictionary (crit_<key> / short_<key>).
# =====================================================================
CRITERIA = [
    ("unit_cost",       "cost"),
    ("lead_time_days",  "cost"),
    ("defect_rate_pct", "cost"),
    ("on_time_pct",     "benefit"),
]
KEYS = [k for k, _ in CRITERIA]
AUTO_DIRECTIONS = dict(CRITERIA)      # detected from what the criterion measures: money / time / defects = cost, on-time = benefit


def set_direction(key, direction):
    """Switch one criterion between "cost" and "benefit" (CRITERIA is edited in place: everything reads it live)."""
    assert direction in ("cost", "benefit")
    for i, (k, _) in enumerate(CRITERIA):
        if k == key:
            CRITERIA[i] = (k, direction)


def directions_sig():
    return tuple(d for _, d in CRITERIA)


def directions_are_auto():
    return dict(CRITERIA) == AUTO_DIRECTIONS


PCT_KEYS = ("defect_rate_pct", "on_time_pct")   # must be within 0..100
WEIGHT_TOL = 0.001      # allowed |sum(weights) - 1| (decimal rounding)
EQUAL_SCORE = 100.0     # score given to everyone when ALL suppliers share the same value
SAME_VALUE_EPS = 1e-12  # values closer than this are treated as equal
TIE_EPS = 1e-9          # two scores closer than this are a tie in the comparison window


def crit_label(key):
    return tr("crit_" + key)


def sup_heading(key, direction):
    """Heading of a criterion column in the supplier table: the SHORT table label + the Cost / Benefit arrow."""
    return D(f"{tr('rk_' + key)} {'↓' if direction == 'cost' else '↑'}")


def crit_short(key):
    return tr("short_" + key)


# =====================================================================
# 3) Ready-made scenarios  (الأمثلة الجاهزة) - names in both languages
#    supplier = (name, unit_cost, lead_time_days, defect_rate_pct, on_time_pct)
# =====================================================================
SCENARIOS = {
    "balanced": {
        "name": {"en": "Balanced comparison of 3 suppliers",
                 "ar": "مقارنة متوازنة بين 3 موردين"},
        "weights": {"unit_cost": 0.25, "lead_time_days": 0.25,
                    "defect_rate_pct": 0.25, "on_time_pct": 0.25},
        "suppliers": [
            ("Al-Noor Steel",  52.0, 10, 2.5, 92),
            ("Gulf Metals",    48.0, 14, 3.8, 88),
            ("Red Sea Supply", 55.0,  7, 1.9, 95),
        ],
    },
    "quality": {
        "name": {"en": "Quality priority & fewer defects",
                 "ar": "أولوية الجودة وتقليل العيوب"},
        "weights": {"unit_cost": 0.15, "lead_time_days": 0.10,
                    "defect_rate_pct": 0.50, "on_time_pct": 0.25},
        "suppliers": [
            ("Precision Parts", 68.0, 12, 0.8, 94),
            ("EcoCast",         59.0,  9, 2.6, 90),
            ("Delta Forge",     54.0, 11, 4.1, 86),
            ("Najd Industrial", 63.0, 13, 1.2, 91),
        ],
    },
    "price": {
        "name": {"en": "Sharp competition on price & delivery",
                 "ar": "منافسة حادة على السعر والالتزام"},
        "weights": {"unit_cost": 0.40, "lead_time_days": 0.10,
                    "defect_rate_pct": 0.10, "on_time_pct": 0.40},
        "suppliers": [
            ("Alpha Trading", 41.5,  8, 2.9, 96),
            ("Beta Supplies", 40.8,  9, 3.1, 94),
            ("Gamma Co.",     42.3,  7, 2.7, 97),
            ("Delta Source",  40.2, 10, 3.4, 92),
        ],
    },
    "speed": {
        "name": {"en": "Fast delivery & short waiting time",
                 "ar": "سرعة التوريد وتقليل زمن الانتظار"},
        "weights": {"unit_cost": 0.15, "lead_time_days": 0.45,
                    "defect_rate_pct": 0.15, "on_time_pct": 0.25},
        "suppliers": [
            ("FastTrack Supply", 60.0,  3, 2.8, 93),
            ("Swift Metals",     57.0,  4, 3.1, 90),
            ("Steady Source",    52.0,  9, 2.0, 96),
            ("Horizon Parts",    50.0, 12, 1.8, 94),
            ("Budget Bulk",      44.0, 16, 3.5, 85),
        ],
    },
    "close": {
        "name": {"en": "Suppliers with very close costs",
                 "ar": "موردون متقاربون في التكلفة"},
        "weights": {"unit_cost": 0.20, "lead_time_days": 0.25,
                    "defect_rate_pct": 0.30, "on_time_pct": 0.25},
        "suppliers": [
            ("Zenith Co",    25.0,  8, 2.2, 93),
            ("Orion Supply", 25.2,  7, 2.9, 91),
            ("Pioneer Ltd",  24.9, 10, 1.8, 95),
            ("Summit Trade", 25.1,  9, 3.4, 89),
        ],
    },
    "reliability": {
        "name": {"en": "Reliability & on-time delivery",
                 "ar": "الموثوقية والالتزام بالمواعيد"},
        "weights": {"unit_cost": 0.15, "lead_time_days": 0.15,
                    "defect_rate_pct": 0.20, "on_time_pct": 0.50},
        "suppliers": [
            ("Meridian Freight", 58.0,  8, 2.4, 98.5),
            ("Atlas Metals",     53.0,  9, 3.0, 96.0),
            ("Cedar Industrial", 49.0, 11, 2.0, 90.0),
            ("Nile Components",  46.0, 15, 3.8, 84.0),
        ],
    },
}
DEFAULT_SCENARIO = "balanced"    # id used at start-up and by the Reset button


def scenario_name(sid):
    """Scenario display name in the current language."""
    return SCENARIOS[sid]["name"][LANG]


# =====================================================================
# 4) Calculation engine  (محرك الحسابات - بدون واجهة)
# =====================================================================
# ---------- 4.1 parsing & cleaning ----------
class DataError(ValueError):
    """Raised with a list of human-readable problems (used for CSV validation)."""
    def __init__(self, problems):
        super().__init__("\n".join(problems))
        self.problems = problems


def fnum(v, nd=2):
    """Fixed-decimals number text - the ONE place where results (scores, gaps, means, weights) are formatted."""
    return f"{v:.{nd}f}"


def flead(v):
    """A gap in points with its sign: '+12.50'."""
    return "+" + fnum(v, 2)


def fmt_num(v):
    """Plain number text for tables (no scientific notation, up to 6 decimals)."""
    return f"{v:.6f}".rstrip("0").rstrip(".") or "0"


def clean_name(name):
    """Trim the name and collapse repeated spaces:  '  Al   Noor ' -> 'Al Noor'."""
    return " ".join(str(name).split())


_PLAIN_NUMBER = re.compile(r"[+-]?\d+(?:\.\d+)?")      # fast path: nothing to clean
_CURRENCY = re.compile(r"(sar|usd|eur|aed|gbp|sr|ريال|ر\.س|رس|دولار|يورو|[$€£﷼%])", re.I)
_DIGITS_AR = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫٬", "01234567890123456789.,")


def clean_number_text(text):
    """
    '  1,250.50 SAR ' -> '1250.50' ; '92%' -> '92' ; '50,5' -> '50.5' ; '١٢٣' -> '123'.
    Removes spaces, % and currency marks and thousands separators. Anything else is left for float() to reject.
    """
    t = str(text).translate(_DIGITS_AR)
    t = _CURRENCY.sub("", t)
    t = re.sub(r"[\s\u00a0\u202f']", "", t)
    if "," in t and "." in t:                                   # the LAST separator is the decimal point
        dec = "," if t.rfind(",") > t.rfind(".") else "."
        t = t.replace("." if dec == "," else ",", "").replace(dec, ".")
    elif "," in t:
        if re.fullmatch(r"[+-]?\d{1,3}(,\d{3})+", t):             # 1,250 / 1,250,000 -> thousands
            t = t.replace(",", "")
        else:                                                    # 50,5 -> decimal comma
            t = t.replace(",", ".")
    return t


def parse_row(name, *raw_values):
    """
    Validate ONE supplier row and return {'name':..., criterion: float, ...}.
    Rejects: empty name/cells, non-numbers, NaN/Infinity, negatives, % outside 0..100.
    Error messages are returned in the current language.
    """
    name = clean_name(name)
    if not name:
        raise ValueError(tr("err_name_empty"))
    if len(raw_values) != len(KEYS):
        raise ValueError(tr("err_count", n=len(KEYS), s=name))
    row = {"name": name}
    for key, raw in zip(KEYS, raw_values):
        if type(raw) in (int, float):                    # numbers read from Excel: no text round trip
            v, text = float(raw), raw
        else:
            text = "" if raw is None else str(raw).strip()
            if text == "":
                raise ValueError(tr("err_cell_empty", k=key, s=name))
            try:
                v = float(text) if _PLAIN_NUMBER.fullmatch(text) else float(clean_number_text(text))
            except ValueError:                           # accepts 50,5 / 92% / 1,250 SAR / Arabic digits
                raise ValueError(tr("err_not_number", t=text, k=key, s=name))
        if not math.isfinite(v):                         # blocks 'nan' / 'inf'
            raise ValueError(tr("err_not_finite", t=text, k=key, s=name))
        if v < 0:
            raise ValueError(tr("err_negative", k=key, s=name))
        if key in PCT_KEYS and v > 100:
            raise ValueError(tr("err_pct_range", k=key, s=name))
        row[key] = v
    return row


def _read_text(path):
    """Read a CSV file as text. Supports UTF-8 (with/without BOM), UTF-16 and Arabic Windows cp1256."""
    with open(path, "rb") as f:
        raw = f.read()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16")
    for enc in ("utf-8-sig", "cp1256"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise DataError([tr("err_unreadable")])


class MissingLibrary(Exception):
    """An OPTIONAL library (openpyxl for Excel, reportlab for PDF) is not installed."""
    def __init__(self, pkg):
        super().__init__(pkg)
        self.pkg = pkg


# ---------- 4.2 CSV / Excel readers: flexible column matching (synonyms, any case/spacing, extra columns ignored) ----------
HEADER_SCAN_ROWS = 15            # the header row is searched in the first rows of the file/sheet


@functools.lru_cache(maxsize=4096)
def norm_header(text):
    """'  Defect Rate (%) ' -> 'defectrate' : lower-case, no spaces/punctuation/%, Arabic marks simplified."""
    t = str(text).lower()
    t = re.sub("[ً-ٰٟـ]", "", t)                      # tashkeel + tatweel
    t = t.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ى", "ي").replace("ة", "ه")
    return re.sub(r"[\W_]+", "", t)


_SYN_RAW = {
    "name": ["name", "supplier", "supplier name", "vendor", "vendor name", "company", "company name",
             "المورد", "اسم المورد", "مورد", "الشركة", "اسم الشركة"],
    "unit_cost": ["unit cost", "unit_cost", "cost", "unit price", "price", "price per unit", "cost per unit",
                  "avg cost", "التكلفة", "تكلفة", "تكلفة الوحدة", "السعر", "سعر", "سعر الوحدة"],
    "lead_time_days": ["lead time", "lead time days", "lead_time_days", "leadtime", "lead", "delivery time",
                       "delivery days", "delivery time days", "days", "زمن التوريد", "مدة التوريد",
                       "وقت التوريد", "زمن التسليم", "مدة التسليم"],
    "defect_rate_pct": ["defect", "defects", "defect rate", "defect %", "defect rate pct", "defect_rate_pct",
                        "defective", "defective rate", "reject rate", "rejection rate",
                        "نسبة العيوب", "العيوب", "معدل العيوب", "نسبة الاخطاء"],
    "on_time_pct": ["on time", "on-time", "on time %", "on time pct", "on_time_pct", "on time delivery",
                    "on-time delivery", "on time delivery rate", "otd", "delivery on time", "punctuality",
                    "الالتزام", "نسبة الالتزام", "الالتزام بالمواعيد", "التسليم في الوقت", "التسليم بالموعد"],
}
HEADER_SYNONYMS = {k: {norm_header(a) for a in v} for k, v in _SYN_RAW.items()}
HEADER_SYNONYMS["name"].discard("")


def map_columns(header_cells):
    """
    Match the header cells to our five columns -> {key: column index} (only the keys found).
    An exact synonym wins; otherwise a header that CONTAINS a synonym of 4+ letters
    (e.g. 'Avg Unit Cost (SAR)') is accepted. Every column is used at most once.
    """
    cands = []
    for i, h in enumerate(header_cells):
        nh = norm_header(h)
        if not nh:
            continue
        for key, syns in HEADER_SYNONYMS.items():
            if nh in syns:
                cands.append((2, len(nh), -i, key, i))
            else:
                best = max((len(s) for s in syns if len(s) >= 4 and s in nh), default=0)
                if best:
                    cands.append((1, best, -i, key, i))
    mapping, used = {}, set()
    for score, ln, _, key, i in sorted(cands, reverse=True):
        if key not in mapping and i not in used:
            mapping[key] = i
            used.add(i)
    return mapping


def find_header(rows, limit=HEADER_SCAN_ROWS):
    """
    rows: list of (row_number, [cells]). Look for the header in the first `limit` non-empty rows
    (a report title or blank lines may sit above it). Returns (position in rows, mapping, cells).
    First row that has ALL five columns wins; otherwise the row with the most columns (for the error message).
    """
    best = None
    seen = 0
    for pos, (n, cells) in enumerate(rows):
        if not any(str(c).strip() for c in cells):
            continue
        seen += 1
        m = map_columns(cells)
        if len(m) == len(KEYS) + 1:
            return pos, m, cells
        if best is None or len(m) > len(best[1]):
            best = (pos, m, cells)
        if seen >= limit:
            break
    return best if best else (None, {}, [])


MAX_PROBLEMS = 200                # stop collecting after this many row problems (huge broken files)
BRAND = "RateVend"                # product name (never translated)
MAX_BARS = 25                     # the bar chart shows the best 25 suppliers (the tables always show all)
FILL_SLICE = 2500                 # big tables are filled in slices of this many rows (window stays responsive)
IMPORT_POLL_MS = 30               # how often the window looks for news from the file-reading thread
IMPORT_DIALOG_DELAY_MS = 250      # the progress window appears only if reading takes longer than this
_HEAD_WINDOW = 60                 # raw rows inspected to find the header of an Excel sheet


def _row_has_data(cells):
    return any(c not in ("", None) and str(c).strip() for c in cells)


def _take_head(rows, limit=HEADER_SCAN_ROWS):
    """Pull just enough rows from a (lazy) row stream to see `limit` non-empty rows; return (head, rest)."""
    it, head, seen = iter(rows), [], 0
    for item in it:
        head.append(item)
        if _row_has_data(item[1]):
            seen += 1
            if seen >= limit:
                break
    return head, it


def _check_columns(idx, header):
    """Raise a DataError naming the missing columns (and the columns that WERE found)."""
    required = ["name"] + KEYS
    missing = [c for c in required if c not in idx]
    if missing:
        found = [str(h).strip() for h in header if str(h).strip()][:8]
        raise DataError([tr("err_missing_cols", c=", ".join(missing)),
                         tr("err_required_cols", c=", ".join(required)),
                         tr("err_found_cols", c=", ".join(found) if found else "-")])


def validate_rows(body, idx, unit="line", progress=None):
    """
    Core loop over the data rows (a lazy stream of (row_number, cells)); `idx` maps our columns to cell
    positions. Only the five needed cells of every row are touched, blank rows are skipped, duplicates are
    found with a dict (O(1)), and at most MAX_PROBLEMS problems are collected before scanning stops.
    `progress(row_number)` (optional) is called every 2048 rows - it may raise UserCancelled to stop.
    """
    line_key = "err_line" if unit == "line" else "err_row"
    dup_key = "err_duplicate" if unit == "line" else "err_duplicate_row"
    cols = [idx["name"]] + [idx[k] for k in KEYS]
    need = max(cols) + 1
    problems, out, seen = [], [], {}
    for n, cells in body:
        if progress is not None and not n & 2047:
            progress(n)
        if len(cells) < need:
            cells = list(cells) + [""] * (need - len(cells))
        vals = [cells[i] for i in cols]
        if not _row_has_data(vals):
            continue                                             # blank line / row (or notes only)
        try:
            row = parse_row(*vals)
        except ValueError as e:
            problems.append(tr(line_key, n=n, p=e))
        else:
            key = row["name"].lower()
            if key in seen:
                problems.append(tr(dup_key, n=n, s=row["name"], l=seen[key]))
            else:
                seen[key] = n
                out.append(row)
        if len(problems) >= MAX_PROBLEMS:
            problems.append(tr("err_more", n=MAX_PROBLEMS))
            break
    if not problems and not out:
        problems.append(tr("err_no_rows"))
    if problems:
        raise DataError(problems)
    return out


def validate_grid(rows, unit="line", progress=None):
    """
    Validate a whole table given as (row_number, [cells]) rows - a list or a lazy stream. Title lines, blank
    rows and extra columns are allowed. Returns supplier dicts or raises DataError listing the problems.
    """
    head, rest = _take_head(rows)
    pos, idx, header = find_header(head)
    if pos is None:
        raise DataError([tr("err_empty_file")])
    _check_columns(idx, header)
    return validate_rows(itertools.chain(head[pos + 1:], rest), idx, unit, progress)




def read_csv_rows(path, progress=None):
    """
    Read + validate a suppliers CSV file: ',' ';' or Tab delimiter (detected on the first lines only),
    UTF-8 / UTF-16 / Arabic cp1256, header anywhere in the first rows, synonyms, extra columns ignored.
    Rows are streamed from the csv reader, so a big file is parsed once without building a row list.
    """
    text = _read_text(path)
    sample = [ln for ln in text[:20000].lstrip("﻿").splitlines() if ln.strip()][:HEADER_SCAN_ROWS]
    delim = max([",", ";", "\t"], key=lambda d: sum(ln.count(d) for ln in sample)) if sample else ","
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delim)
    rows = ((reader.line_num, cells) for cells in reader)         # physical line numbers
    try:
        return validate_grid(rows, "line", progress)
    except csv.Error as e:
        raise DataError([tr("err_bad_csv", e=e)])


def _cell_text(v):
    """Excel cell value -> text (used for header cells and supplier names)."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() and abs(v) < 1e15 else repr(v)
    return str(v)


class UserCancelled(Exception):
    """The user closed the 'choose a sheet' window."""


_PCT_SAMPLE_ROWS = 50


def _xlsx_body(ws, first_row, idx):
    """
    Stream the data rows of one worksheet as (row_number, [name, cost, lead, defect, on-time]), reading plain
    values only (the fast path of openpyxl) and only up to the last needed column.
    Percent columns: Excel stores a cell formatted as % as a fraction (92% -> 0.92). The number format of the two
    percent columns is checked ONCE on the first rows; in a %-formatted column the values 0..1 are scaled to 0..100,
    so they match a typed 92.
    """
    cols = [idx["name"]] + [idx[k] for k in KEYS]
    last = max(cols) + 1
    scale = set()
    for k in PCT_KEYS:
        i = idx[k]
        for row in ws.iter_rows(min_row=first_row, max_row=first_row + _PCT_SAMPLE_ROWS, min_col=i + 1,
                                max_col=i + 1):
            c = row[0]
            if type(getattr(c, "value", None)) in (int, float):
                if "%" in (getattr(c, "number_format", "") or ""):
                    scale.add(i)
                break                                  # the first numeric cell decides
    for n, row in enumerate(ws.iter_rows(min_row=first_row, max_col=last, values_only=True), start=first_row):
        out = []
        for i in cols:
            v = row[i] if i < len(row) else None
            if i in scale and type(v) in (int, float) and 0 <= v <= 1:
                v = round(v * 100, 10)
            out.append(v)
        out[0] = _cell_text(out[0])
        yield n, out


def read_xlsx_rows(path, sheet=None, choose=None, progress=None):
    """
    Read + validate suppliers from an Excel .xlsx file (optional library 'openpyxl').
    * sheet=NAME            -> read that sheet only.
    * otherwise every visible sheet is inspected by reading only its first rows (cheap): the sheets that contain
      all five columns are candidates; one candidate is used automatically, several -> choose(list_of_names)
      is asked (None -> the first).
    * Only the chosen sheet is read completely, as a stream, touching only the five needed columns.
    Cached formula results are used (data_only=True).
    """
    try:
        import openpyxl
    except ImportError:
        raise MissingLibrary("openpyxl")
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except OSError:
        raise                                   # missing file / permission problem -> shown by the GUI
    except Exception:
        raise DataError([tr("err_bad_xlsx")])   # not a zip / corrupted / wrong format
    try:
        sheets = [ws for ws in wb.worksheets
                  if (sheet is None or ws.title == sheet)
                  and not (sheet is None and getattr(ws, "sheet_state", "visible") != "visible" and len(wb.worksheets) > 1)]
        if not sheets:
            raise DataError([tr("err_empty_file")])
        info = {}                                # sheet title -> (matched columns, header row number, idx, header)
        try:
            for ws in sheets:
                head = [(n, [_cell_text(v) for v in row])
                        for n, row in enumerate(ws.iter_rows(max_row=_HEAD_WINDOW, values_only=True), start=1)]
                pos, idx, header = find_header(head)
                info[ws.title] = (len(idx) if pos is not None else 0,
                                  head[pos][0] if pos is not None else 0, idx, header)
        except DataError:
            raise
        except Exception:
            raise DataError([tr("err_bad_xlsx")])
        by_title = {ws.title: ws for ws in sheets}
        full = [t for t, v in info.items() if v[0] == len(KEYS) + 1]
        if len(full) == 1 or sheet is not None or len(sheets) == 1:
            name = full[0] if len(full) == 1 else next(iter(by_title))
        elif len(full) > 1:
            picked = choose(full) if choose else full[0]
            if picked is None:
                raise UserCancelled()
            name = picked
        else:                                   # no sheet has everything: report on the closest one
            name = max(info, key=lambda t: info[t][0])
            try:
                _check_columns(info[name][2], info[name][3])
            except DataError as e:
                raise DataError([tr("err_sheets_checked", s=", ".join(by_title))] + e.problems)
        count, hdr_row, idx, header = info[name]
        if not count:
            raise DataError([tr("err_empty_file")])
        _check_columns(idx, header)
        try:
            return validate_rows(_xlsx_body(by_title[name], hdr_row + 1, idx), _CANON, "row", progress)
        except (DataError, UserCancelled):
            raise
        except Exception:
            raise DataError([tr("err_bad_xlsx")])
    finally:
        wb.close()


_CANON = {"name": 0, **{k: i + 1 for i, k in enumerate(KEYS)}}      # column order produced by _xlsx_body


def read_suppliers_file(path, choose=None, sheet=None, progress=None):
    """Choose the reader from the file extension: Excel (.xlsx/.xlsm) or CSV (anything else)."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        return read_xlsx_rows(path, sheet=sheet, choose=choose, progress=progress)
    if ext == ".xls":
        raise DataError([tr("err_xls")])
    return read_csv_rows(path, progress)


# ---------- 4.3 calculation: normalisation (0-100) -> weighted score -> ranking -> statistics ----------
def weights_are_valid(weights):
    """The weights must add up to 1.0, with a tolerance of +-0.001 for decimal fractions."""
    return abs(sum(weights.values()) - 1.0) <= WEIGHT_TOL


def _spread(suppliers, key):
    vals = [s[key] for s in suppliers]
    return min(vals), max(vals)


def equal_criteria(suppliers):
    """Keys of criteria where ALL suppliers have the same value (they cannot separate suppliers)."""
    if len(suppliers) < 2:
        return []
    out = []
    for key in KEYS:
        lo, hi = _spread(suppliers, key)
        if hi - lo <= SAME_VALUE_EPS:
            out.append(key)
    return out


DQ_MAX_ROWS = 20000          # the outlier / duplicate checks are skipped for huge lists (they stay instant)


def data_quality_notes(suppliers):
    """Short, honest warnings about the loaded data: [(code, {args})]. Empty list = nothing suspicious."""
    notes, n = [], len(suppliers)
    if n == 0:
        return notes
    if n < 3:
        notes.append(("dq_few", {"n": n}))
    for key in KEYS:
        lo, hi = _spread(suppliers, key)
        if n >= 2 and hi - lo <= SAME_VALUE_EPS:
            notes.append(("dq_flat", {"c": crit_label(key)}))
        elif dict(CRITERIA)[key] == "cost" and key in ("unit_cost", "lead_time_days") and lo <= 0:
            who = next(s["name"] for s in suppliers if s[key] <= 0)
            notes.append(("dq_zero", {"c": crit_label(key), "s": who}))
    if 8 <= n <= DQ_MAX_ROWS:
        for key in KEYS:
            vals = sorted(s[key] for s in suppliers)
            q1, q3 = vals[n // 4], vals[(3 * n) // 4]
            iqr = q3 - q1
            if iqr <= SAME_VALUE_EPS:
                continue
            lo_f, hi_f = q1 - 3 * iqr, q3 + 3 * iqr
            odd = next((s for s in suppliers if s[key] < lo_f or s[key] > hi_f), None)
            if odd is not None:
                notes.append(("dq_outlier", {"c": crit_label(key), "s": odd["name"], "v": fmt_num(odd[key])}))
    if 2 <= n <= DQ_MAX_ROWS:
        seen = {}
        for s_ in suppliers:
            sig = tuple(s_[k] for k in KEYS)
            if sig in seen:
                notes.append(("dq_dup", {"a": seen[sig], "b": s_["name"]}))
                break
            seen[sig] = s_["name"]
    return notes


def normalize_scores(suppliers):
    """
    Convert every criterion to a unified 0-100 score (min-max scaling):
      benefit (higher is better):  score = (x - min) / (max - min) * 100
      cost    (lower  is better):  score = (max - x) / (max - min) * 100
    EDGE CASE: if max == min (all suppliers equal) the formula would divide by zero,
    so everyone receives EQUAL_SCORE (100): nobody is worse than anybody else.
    """
    scores = {s["name"]: {} for s in suppliers}
    for key, direction in CRITERIA:
        lo, hi = _spread(suppliers, key)
        for s in suppliers:
            if hi - lo <= SAME_VALUE_EPS:
                sc = EQUAL_SCORE
            elif direction == "cost":
                sc = (hi - s[key]) / (hi - lo) * 100
            else:
                sc = (s[key] - lo) / (hi - lo) * 100
            scores[s["name"]][key] = sc
    return scores


def weighted_ranking(suppliers, weights):
    """
    Weighted score = sum( weight_i * normalized_score_i )   (result 0-100)
    Returns the list sorted descending; tied suppliers share the same rank.
    """
    norm = normalize_scores(suppliers)
    out = []
    for s in suppliers:
        total = sum(weights[k] * norm[s["name"]][k] for k in KEYS)
        out.append({"name": s["name"], "raw": s, "norm": norm[s["name"]], "total": total})
    out.sort(key=lambda r: (-r["total"], r["name"]))
    # rank = 1 + number of suppliers with a strictly higher (6-decimal) score; the list is sorted, so a tie
    # group simply starts at the position of its first member  -> O(n log n) instead of O(n^2)
    prev, first = None, 0
    for i, r in enumerate(out):
        score = round(r["total"], 6)
        if score != prev:
            prev, first = score, i
        r["rank"] = first + 1
    return out


def evaluate(suppliers, weights):
    """
    The whole calculation as ONE pure function (no widgets): min-max normalisation (0-100) -> weighted scores
    -> ranking, plus the descriptive statistics and the criteria on which all suppliers are equal.
    Returns (ranking, stats, equal_criteria_keys).
    """
    return weighted_ranking(suppliers, weights), descriptive_stats(suppliers), equal_criteria(suppliers)


def descriptive_stats(suppliers):
    """Mean / Min / Max of the raw values of each criterion."""
    stats = {}
    for key in KEYS:
        vals = [s[key] for s in suppliers]
        stats[key] = (sum(vals) / len(vals), min(vals), max(vals))
    return stats


def compare_suppliers(ranking, name_a, name_b, weights):
    """
    Head-to-head comparison of two suppliers (مقارنة مباشرة بين موردَين).
    For every criterion it returns: raw values, unified 0-100 scores, the weighted score
    (weight x score = the points the criterion adds to the final score) and who is better.
    "Better" is decided on the unified score, so it is right for both cost and benefit criteria.
    The sum of the weighted scores of a supplier equals its final weighted score.
    """
    by = {r["name"]: r for r in ranking}
    a, b = by[name_a], by[name_b]
    rows = []
    for key, direction in CRITERIA:
        sa, sb = a["norm"][key], b["norm"][key]
        better = "a" if sa - sb > TIE_EPS else "b" if sb - sa > TIE_EPS else None
        rows.append({"key": key, "label": crit_label(key), "direction": direction,
                     "raw_a": a["raw"][key], "raw_b": b["raw"][key],
                     "score_a": sa, "score_b": sb, "weight": weights[key],
                     "w_a": weights[key] * sa, "w_b": weights[key] * sb, "better": better})

    def biggest_edge(side):       # criterion where this side gains the most points
        mine = [r for r in rows if r["better"] == side]
        return max(mine, key=lambda r: abs(r["w_a"] - r["w_b"])) if mine else None

    wins_a = sum(1 for r in rows if r["better"] == "a")
    wins_b = sum(1 for r in rows if r["better"] == "b")
    return {"rows": rows, "total_a": a["total"], "total_b": b["total"],
            "diff": a["total"] - b["total"], "wins_a": wins_a, "wins_b": wins_b,
            "ties": len(rows) - wins_a - wins_b,
            "edge_a": biggest_edge("a"), "edge_b": biggest_edge("b")}


# ---------- 4.4 explanation: why is #1 ahead of #2 ----------
def explain_lead(ranking, weights):
    """
    Why is the best supplier ahead of the runner-up?  (لماذا تصدّر المورد الأول؟)
    For every criterion: delta = weighted score of #1 - weighted score of #2  (weight x score points).
    The deltas always add up to the final score gap. Also lists the criteria where #1 has the best
    unified score of ALL suppliers (criteria where everybody is equal are not counted).
    """
    a, b = ranking[0], ranking[1]
    c = compare_suppliers(ranking, a["name"], b["name"], weights)
    deltas = sorted(({"key": r["key"], "delta": r["w_a"] - r["w_b"]} for r in c["rows"]),
                    key=lambda d: -d["delta"])
    best_in = []
    for key in KEYS:
        scores = [r["norm"][key] for r in ranking]
        if a["norm"][key] >= max(scores) - TIE_EPS and max(scores) - min(scores) > TIE_EPS:
            best_in.append(key)
    pos = [d for d in deltas if d["delta"] > TIE_EPS]
    neg = sorted((d for d in deltas if d["delta"] < -TIE_EPS), key=lambda d: d["delta"])
    return {"best": a["name"], "second": b["name"], "total_a": a["total"], "total_b": b["total"],
            "diff": a["total"] - b["total"], "tied": a["total"] - b["total"] <= TIE_EPS,
            "deltas": deltas, "top": pos[0] if pos else None, "pos": pos, "neg": neg, "best_in": best_in}


def why_lines(ex):
    """The explanation as 2-3 short sentences in the current language (used by the screen and the PDF)."""
    sep = list_sep()
    if ex["tied"] or not ex["top"]:
        lines = [tr("why_head_tie", a=ex["best"], b=ex["second"], t=fnum(ex['total_a'], 2))]
    else:
        lines = [tr("why_head", a=ex["best"], b=ex["second"], d=fnum(ex['diff'], 2),
                    c=crit_label(ex["top"]["key"]), g=fnum(ex['top']['delta'], 2))]
    if ex["best_in"]:
        lines.append(tr("why_best_in", a=ex["best"], n=len(ex["best_in"]), m=len(KEYS),
                        c=sep.join(crit_label(k) for k in ex["best_in"])))
    elif not ex["tied"]:
        lines.append(tr("why_best_none", a=ex["best"]))
    if ex["neg"] and not ex["tied"]:
        w = ex["neg"][0]
        lines.append(tr("why_cost", b=ex["second"], c=crit_label(w["key"]), g=fnum(-w['delta'], 2)))
    return lines


# ---------- 4.5 helpers: change tracking, result cache, error text, background job ----------
_VERSIONS = itertools.count(1)


class TrackedList(list):
    """A list that gets a NEW `version` number on every change, so "did the data change?" is one comparison
    (no need to copy or scan thousands of rows every time a weight is typed)."""
    def __init__(self, items=()):
        super().__init__(items)
        self.version = next(_VERSIONS)


def _bumping(name):
    base = getattr(list, name)

    @functools.wraps(base)
    def wrapper(self, *args, **kwargs):
        result = base(self, *args, **kwargs)
        self.version = next(_VERSIONS)
        return result
    return wrapper


for _name in ("append", "extend", "insert", "pop", "remove", "clear", "sort", "reverse",
              "__setitem__", "__delitem__", "__iadd__", "__imul__"):
    setattr(TrackedList, _name, _bumping(_name))


def fingerprint(suppliers):
    """Short fingerprint of ALL supplier values: (count, 64-bit hash). The same data gives the same fingerprint."""
    return len(suppliers), hash(tuple(tuple(s.values()) for s in suppliers))


class EvalCache:
    """Remembers the LAST evaluation under key = (supplier fingerprint, weights tuple).
    get() returns the stored result when the key is identical, else None; .hits / .misses count the outcomes."""
    def __init__(self):
        self.key = self.value = None
        self.hits = self.misses = 0

    def get(self, key):
        if self.key is not None and key == self.key:
            self.hits += 1
            return self.value
        self.misses += 1
        return None

    def put(self, key, value):
        self.key, self.value = key, value


def format_problems(problems, limit=8):
    """Text of the 'file rejected' message: heading, the first `limit` problems, '... and N more', expected format."""
    text = tr("mb_csv_head") + "\n\n" + "\n".join("\u2022 " + p for p in problems[:limit])
    if len(problems) > limit:
        text += "\n" + tr("mb_csv_more", n=len(problems) - limit)
    return text + "\n\n" + tr("mb_csv_expected")


class BackgroundJob(threading.Thread):
    """Runs work(job) on a worker thread so the window never freezes while a big file is read.
    The worker touches NO widgets: it reports through `inbox` ("done" / "error" / "ask"), which the GUI thread
    polls with after(). job.progress(rows) is called by the readers; it raises UserCancelled once the user
    pressed Cancel. job.ask(...) blocks the worker until the GUI thread has answered (e.g. 'which sheet?')."""
    def __init__(self, work):
        super().__init__(daemon=True)
        self._work, self.rows, self.cancelled = work, 0, False
        self.inbox = queue.SimpleQueue()

    def run(self):
        try:
            self.inbox.put(("done", self._work(self), None))
        except BaseException as e:                       # handed to the GUI thread, never lost
            self.inbox.put(("error", e, None))

    def progress(self, rows):
        self.rows = rows
        if self.cancelled:
            raise UserCancelled()

    def ask(self, question, arg):
        reply = {"event": threading.Event(), "value": None}
        self.inbox.put(("ask", (question, arg), reply))
        reply["event"].wait()
        return reply["value"]


# =====================================================================
# 4b) PDF report  (تقرير PDF)   - needs the optional 'reportlab' library
#     reportlab does not shape Arabic by itself, so a small Arabic shaper (joins the letters
#     and puts the text in visual order) is included here. It needs a TrueType font that has
#     Arabic glyphs (Arial / Tahoma / Segoe UI on Windows, DejaVu Sans on Linux). If no such
#     font exists the report is written in English instead of failing.
# =====================================================================
# code point -> (isolated, final[, initial, medial])   (Arabic Presentation Forms-B)
_AR = {
    0x0621: (0xFE80, 0xFE80), 0x0622: (0xFE81, 0xFE82), 0x0623: (0xFE83, 0xFE84),
    0x0624: (0xFE85, 0xFE86), 0x0625: (0xFE87, 0xFE88), 0x0626: (0xFE89, 0xFE8A, 0xFE8B, 0xFE8C),
    0x0627: (0xFE8D, 0xFE8E), 0x0628: (0xFE8F, 0xFE90, 0xFE91, 0xFE92), 0x0629: (0xFE93, 0xFE94),
    0x062A: (0xFE95, 0xFE96, 0xFE97, 0xFE98), 0x062B: (0xFE99, 0xFE9A, 0xFE9B, 0xFE9C),
    0x062C: (0xFE9D, 0xFE9E, 0xFE9F, 0xFEA0), 0x062D: (0xFEA1, 0xFEA2, 0xFEA3, 0xFEA4),
    0x062E: (0xFEA5, 0xFEA6, 0xFEA7, 0xFEA8), 0x062F: (0xFEA9, 0xFEAA), 0x0630: (0xFEAB, 0xFEAC),
    0x0631: (0xFEAD, 0xFEAE), 0x0632: (0xFEAF, 0xFEB0), 0x0633: (0xFEB1, 0xFEB2, 0xFEB3, 0xFEB4),
    0x0634: (0xFEB5, 0xFEB6, 0xFEB7, 0xFEB8), 0x0635: (0xFEB9, 0xFEBA, 0xFEBB, 0xFEBC),
    0x0636: (0xFEBD, 0xFEBE, 0xFEBF, 0xFEC0), 0x0637: (0xFEC1, 0xFEC2, 0xFEC3, 0xFEC4),
    0x0638: (0xFEC5, 0xFEC6, 0xFEC7, 0xFEC8), 0x0639: (0xFEC9, 0xFECA, 0xFECB, 0xFECC),
    0x063A: (0xFECD, 0xFECE, 0xFECF, 0xFED0), 0x0641: (0xFED1, 0xFED2, 0xFED3, 0xFED4),
    0x0642: (0xFED5, 0xFED6, 0xFED7, 0xFED8), 0x0643: (0xFED9, 0xFEDA, 0xFEDB, 0xFEDC),
    0x0644: (0xFEDD, 0xFEDE, 0xFEDF, 0xFEE0), 0x0645: (0xFEE1, 0xFEE2, 0xFEE3, 0xFEE4),
    0x0646: (0xFEE5, 0xFEE6, 0xFEE7, 0xFEE8), 0x0647: (0xFEE9, 0xFEEA, 0xFEEB, 0xFEEC),
    0x0648: (0xFEED, 0xFEEE), 0x0649: (0xFEEF, 0xFEF0), 0x064A: (0xFEF1, 0xFEF2, 0xFEF3, 0xFEF4),
}
_LAM_ALEF = {0x0622: (0xFEF5, 0xFEF6), 0x0623: (0xFEF7, 0xFEF8),
             0x0625: (0xFEF9, 0xFEFA), 0x0627: (0xFEFB, 0xFEFC)}
_MIRROR = str.maketrans("()[]{}<>", ")(][}{><")


def _is_ar(ch):
    return 0x0600 <= ord(ch) <= 0x06FF or 0xFB50 <= ord(ch) <= 0xFEFF


def shape_arabic(text):
    """Replace Arabic letters by their joined forms (initial / medial / final / isolated)."""
    ch = [c for c in text if not 0x064B <= ord(c) <= 0x0652]       # drop diacritics
    out, i, n = [], 0, len(ch)
    while i < n:
        c = ord(ch[i])
        if c not in _AR:
            out.append(ch[i])
            i += 1
            continue
        forms = _AR[c]
        prev = i > 0 and ord(ch[i - 1]) in _AR and len(_AR[ord(ch[i - 1])]) == 4   # joins forward?
        if c == 0x0644 and i + 1 < n and ord(ch[i + 1]) in _LAM_ALEF:             # lam + alef
            lig = _LAM_ALEF[ord(ch[i + 1])]
            out.append(chr(lig[1] if prev else lig[0]))
            i += 2
            continue
        nxt = i + 1 < n and ord(ch[i + 1]) in _AR and ord(ch[i + 1]) != 0x0621
        if len(forms) == 4:
            f = forms[3] if prev and nxt else forms[1] if prev else forms[2] if nxt else forms[0]
        else:
            f = forms[1] if prev else forms[0]
        out.append(chr(f))
        i += 1
    return "".join(out)


def visual(text, rtl):
    """
    Text -> string to draw left-to-right on the PDF page.
    Arabic words are shaped and reversed; Latin words / numbers keep their order.
    With rtl=True the order of the runs is mirrored too (Arabic reading direction).
    """
    text = str(text)
    if not any(0x0600 <= ord(c) <= 0x06FF for c in text):
        return text
    runs = []                                    # [(is_arabic, [words])]
    for w in shape_arabic(text).split(" "):
        a = any(_is_ar(c) for c in w)
        if not a and runs and runs[-1][0] and w.strip("|•/-") == "":
            a = True                             # a separator right after Arabic text stays with it
        if runs and runs[-1][0] == a:
            runs[-1][1].append(w)
        else:
            runs.append((a, [w]))
    parts = [" ".join(x[::-1].translate(_MIRROR) for x in reversed(ws)) if a else " ".join(ws)
             for a, ws in runs]
    if rtl:
        parts.reverse()
    return " ".join(parts)


def _font_pairs():
    """Candidate (regular, bold) TrueType fonts on Windows / Linux / macOS that exist on this PC."""
    win = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    dv = ("/usr/share/fonts/truetype/dejavu/", "/usr/share/fonts/dejavu/", "/usr/share/fonts/TTF/")
    pairs = [(os.path.join(win, "arial.ttf"), os.path.join(win, "arialbd.ttf")),
             (os.path.join(win, "tahoma.ttf"), os.path.join(win, "tahomabd.ttf")),
             (os.path.join(win, "segoeui.ttf"), os.path.join(win, "segoeuib.ttf"))]
    pairs += [(d + "DejaVuSans.ttf", d + "DejaVuSans-Bold.ttf") for d in dv]
    pairs += [("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
              ("/Library/Fonts/Arial Unicode.ttf", "/Library/Fonts/Arial Unicode.ttf")]
    return [(r, b if os.path.exists(b) else r) for r, b in pairs if os.path.exists(r)]


_WIN_FONT_FILES = {"segoe ui": ("segoeui.ttf", "segoeuib.ttf"), "tahoma": ("tahoma.ttf", "tahomabd.ttf"),
                   "arial": ("arial.ttf", "arialbd.ttf"), "calibri": ("calibri.ttf", "calibrib.ttf")}


def find_font_files(family):
    """
    (regular, bold) TrueType files of an installed font family, or None when the PDF library cannot use it.
    Windows: the Fonts folders (by file name). Linux / macOS: fontconfig (fc-match) when available.
    Only .ttf files that really belong to the family are accepted - never a silent look-alike.
    """
    fam = (family or "").strip()
    if not fam:
        return None
    names = _WIN_FONT_FILES.get(fam.lower())
    if names:
        dirs = [os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"),
                os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts")]
        for d in dirs:
            r, b = os.path.join(d, names[0]), os.path.join(d, names[1])
            if os.path.isfile(r):
                return r, (b if os.path.isfile(b) else r)

    def match(style):
        try:
            out = subprocess.run(["fc-match", "-f", "%{family}|%{file}", f"{fam}:{style}"],
                                 capture_output=True, text=True, timeout=3).stdout
        except Exception:
            return None
        families, _, path = out.rpartition("|")
        if (fam.lower() in [x.strip().lower() for x in families.split(",")]
                and path.lower().endswith(".ttf") and os.path.isfile(path)):
            return path
        return None
    regular = match("regular")
    return (regular, match("bold") or regular) if regular else None


def build_pdf(path, ranking, stats, weights, equal, family=None, info=None):
    """
    Write the evaluation report to `path` as a PDF (A4): summary cards, weights, ranking table,
    statistics, equal-criteria note, formulas and the developer signature on every page.
    The report uses the current language and the same font family as the window (`family`, default: the
    current UI font). If that font cannot be loaded by the PDF library - or has no Arabic glyphs while the
    report contains Arabic - a safe Arabic-capable font is used instead, without any error. `info` (a dict,
    optional) receives requested / used / substituted. Returns True if it had to fall back to English
    (Arabic selected but no Arabic-capable font found). Raises MissingLibrary if reportlab is absent.
    """
    global LANG
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.colors import HexColor, white
        from reportlab.pdfgen import canvas as rl_canvas
        from reportlab.lib.utils import ImageReader
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
    except ImportError:
        raise MissingLibrary("reportlab")

    # ---- fonts: the window's font first; otherwise a safe font that contains Arabic glyphs ----
    need_arabic = LANG == "ar" or any(_has_arabic(r["name"]) for r in ranking)
    requested = str(family or FONT)
    chosen = find_font_files(requested)
    candidates = ([(chosen[0], chosen[1], True)] if chosen else []) + [(r, b, False) for r, b in _font_pairs()]
    reg, bold, ttf, arabic_ok, used = "Helvetica", "Helvetica-Bold", False, False, "Helvetica"
    for r, b, is_chosen in candidates:
        rn, bn = "SE-R%08x" % zlib.crc32(r.encode()), "SE-B%08x" % zlib.crc32(b.encode())   # one name per FILE
        try:
            if rn not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont(rn, r))
            if bn not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont(bn, b))
            face = pdfmetrics.getFont(rn).face
            has_ar = 0xFEDF in face.charToGlyph
        except Exception:
            continue                                      # this file cannot be loaded: try the next one
        fam_name = getattr(face, "familyName", None)
        if isinstance(fam_name, bytes):
            fam_name = fam_name.decode("latin-1", "replace")
        name = requested if is_chosen else str(fam_name or os.path.basename(r))
        if is_chosen:
            if has_ar or not need_arabic:
                reg, bold, ttf, arabic_ok, used = rn, bn, True, has_ar, name
                break
            continue                                      # Arabic needed but missing in this font
        if not ttf or has_ar:
            reg, bold, ttf, arabic_ok, used = rn, bn, True, has_ar, name
        if has_ar:
            break
    if info is not None:
        info.update(requested=requested, used=used, substituted=used.lower() != requested.lower())

    saved, fallback = LANG, False
    if LANG == "ar" and not arabic_ok:
        LANG, fallback = "en", True                  # cannot draw Arabic: write the report in English
    try:
        rtl = is_rtl()
        W, H = A4
        M = 40
        E0, E1 = (W - M, M) if rtl else (M, W - M)       # start edge / end edge of a text line
        pc = {k: HexColor(v) for k, v in PDF_COLORS.items()}
        ink, muted, accent, good, warn, border = (pc[k] for k in ("ink", "muted", "accent", "good", "warn", "border"))
        headbg, zebra, bestbg, band = pc["headbg"], pc["zebra"], pc["bestbg"], pc["band_text"]
        sig = BRAND + " \u2014 Developed by Emad Aljuaid"          # English only, in every language
        c = rl_canvas.Canvas(path, pagesize=A4)
        c.setTitle(BRAND + " - " + tr("pdf_title"))
        c.setAuthor("Emad Aljuaid")
        st = {"y": H, "page": 1}

        def S(x):                                         # text as it must be drawn
            x = str(x)
            if ttf:
                return visual(x, rtl)
            x = x.replace("\u2014", "-").replace("−", "-").replace("Σ", "sum").replace("→", "->").replace("×", "x")
            return x.encode("latin-1", "replace").decode("latin-1")

        def width(x, font, size):
            return pdfmetrics.stringWidth(S(x), font, size)

        def text(x, y, x_text, size=10, font=None, color=ink, align="start"):
            c.setFillColor(color)
            c.setFont(font or reg, size)
            if align == "start":
                align = "right" if rtl else "left"
            elif align == "end":
                align = "left" if rtl else "right"
            {"left": c.drawString, "right": c.drawRightString,
             "center": c.drawCentredString}[align](x, y, S(x_text))

        def fit(x_text, font, size, maxw):
            x_text = str(x_text)
            while size > 7 and width(x_text, font, size) > maxw:
                size -= 0.5
            while len(x_text) > 3 and width(x_text, font, size) > maxw:
                x_text = x_text[:-4] + "..."
            return x_text, size

        def footer():
            c.setStrokeColor(border)
            c.setLineWidth(0.6)
            c.line(M, 46, W - M, 46)
            text(W / 2, 30, sig, 9, bold, accent, "center")
            text(E1, 30, tr("pdf_page", n=st["page"]), 8, reg, muted, "end")

        def new_page():
            footer()
            c.showPage()
            st["page"] += 1
            st["y"] = H - M

        def section(key):
            if st["y"] < 140:
                new_page()
            st["y"] -= 28
            text(E0, st["y"], tr(key), 12, bold, ink)
            c.setStrokeColor(accent)
            c.setLineWidth(1.2)
            c.line(M, st["y"] - 6, W - M, st["y"] - 6)
            st["y"] -= 14

        def table(cols, rows, hl=()):
            """cols: [(header, width, 'start'|'center')] in logical order; mirrored when RTL."""
            order = list(range(len(cols)))
            if rtl:
                order.reverse()
            xs, x = [], M
            for i in order:
                xs.append((i, x))
                x += cols[i][1]

            def cell(cx, col, value, ybase, font, color, size):
                cw = col[1]
                value, size = fit(value, font, size, cw - 12)
                if col[2] == "center":
                    text(cx + cw / 2, ybase, value, size, font, color, "center")
                elif rtl:
                    text(cx + cw - 6, ybase, value, size, font, color, "right")
                else:
                    text(cx + 6, ybase, value, size, font, color, "left")

            def head():
                y = st["y"]
                c.setFillColor(headbg)
                c.rect(M, y - 22, W - 2 * M, 22, stroke=0, fill=1)
                for i, cx in xs:
                    cell(cx, cols[i], cols[i][0], y - 15, bold, muted, 8.5)
                st["y"] -= 22

            head()
            for r, row in enumerate(rows):
                if st["y"] - 20 < 60:
                    new_page()
                    head()
                y = st["y"]
                c.setFillColor(bestbg if r in hl else zebra if r % 2 else white)
                c.rect(M, y - 20, W - 2 * M, 20, stroke=0, fill=1)
                for i, cx in xs:
                    cell(cx, cols[i], row[i], y - 14, bold if r in hl else reg, ink, 9.5)
                st["y"] -= 20
            c.setStrokeColor(border)
            c.setLineWidth(0.6)
            c.line(M, st["y"], W - M, st["y"])

        def split_lines(x_text, size, maxw, font=None):
            """Break a paragraph into lines by the real text width (works for Arabic too)."""
            lines, line = [], ""
            for w in str(x_text).split(" "):
                trial = (line + " " + w).strip()
                if line and width(trial, font or reg, size) > maxw:
                    lines.append(line)
                    line = w
                else:
                    line = trial
            return lines + ([line] if line else [])

        def wrapped(x_text, size, color):
            for line in split_lines(x_text, size, W - 2 * M):
                flush(line, size, color)

        def flush(line, size, color):
            if st["y"] < 70:
                new_page()
            st["y"] -= size + 5
            text(E0, st["y"], line, size, reg, color)

        # ---- header band ----
        c.setFillColor(accent)
        c.rect(0, H - 78, W, 78, stroke=0, fill=1)
        lh = 44                                              # logo on a white tile (start edge of the band)
        lw = lh * 132 / 104
        lx = (E0 - lw) if rtl else E0
        c.setFillColor(white)
        c.roundRect(lx - 5, H - 78 + 13, lw + 10, lh + 8, 6, stroke=0, fill=1)
        c.drawImage(ImageReader(io.BytesIO(base64.b64decode(LOGO_PDF_B64))), lx, H - 78 + 17, lw, lh, mask="auto")
        T0 = E0 + (-1 if rtl else 1) * (lw + 22)             # text starts after the logo
        text(T0, H - 35, BRAND, 22, bold, white)
        text(T0, H - 53, tr("pdf_title"), 11, reg, white)
        text(T0, H - 68, "Developed by Emad Aljuaid", 8.5, reg, band)
        text(E1, H - 53, tr("subtitle"), 9, reg, band, "end")
        text(E1, H - 68, tr("pdf_generated", d=datetime.datetime.now().strftime("%Y-%m-%d %H:%M")),
             8.5, reg, band, "end")
        st["y"] = H - 78

        # ---- opening summary: winner, weights, font used, signature ----
        best, second = ranking[0], ranking[1]
        sep = list_sep(rtl)
        font_line = (tr("pdf_sum_font_sub", f=used, r=requested) if used.lower() != requested.lower()
                     else tr("pdf_sum_font", f=used))
        items = [(tr("pdf_sum_winner", name=best["name"], score=fnum(best["total"], 2),
                     lead=fnum(best["total"] - second["total"], 2), second=second["name"]), bold, 10.5, good),
                 (tr("pdf_sum_weights", w=" \u00b7 ".join(f"{crit_label(k)} {fnum(weights[k] * 100, 1)}%"
                                                         for k in KEYS)), reg, 9, ink),
                 (tr("pdf_sum_data", n=len(ranking), c=len(KEYS)), reg, 9, ink),
                 (font_line, reg, 9, muted),
                 (sig, bold, 9.5, accent)]
        boxed = [(ln, f, sz, col) for t_, f, sz, col in items
                 for ln in split_lines(t_, sz, W - 2 * M - 28, f)]
        box_h = sum(sz + 5 for _, _, sz, _ in boxed) + 18
        top = st["y"] - 14
        c.setFillColor(headbg)
        c.setStrokeColor(border)
        c.setLineWidth(0.8)
        c.roundRect(M, top - box_h, W - 2 * M, box_h, 8, stroke=1, fill=1)
        c.setFillColor(accent)
        c.rect(E0 - 4 if rtl else E0, top - box_h + 8, 4, box_h - 16, stroke=0, fill=1)
        yy = top - 12
        for ln, f, sz, col in boxed:
            yy -= sz + 5 - 4
            text(E0 + (-14 if rtl else 14), yy, ln, sz, f, col)
            yy -= 4
        st["y"] = top - box_h

        # ---- summary cards ----
        section("pdf_sec_summary")
        totals = [r["total"] for r in ranking]
        cards = [(tr("kpi_best"), best["name"], tr("kpi_best_sub", s=fnum(best['total'], 2)), good),
                 (tr("kpi_lead"), flead(best['total'] - second['total']),
                  tr("kpi_tie_sub" if abs(best["total"] - second["total"]) < TIE_EPS else "kpi_lead_sub",
                     n=second["name"]), accent),
                 (tr("kpi_count"), str(len(ranking)), tr("kpi_count_sub"), ink),
                 (tr("kpi_avg"), fnum(sum(totals) / len(totals), 2),
                  tr("kpi_avg_sub", lo=fnum(min(totals), 2), hi=fnum(max(totals), 2)), ink)]
        gap = 8
        bw = (W - 2 * M - 3 * gap) / 4
        top = st["y"] - 4
        for i, (cap, val, sub, col) in enumerate(cards):
            bx = M + mirror(i, 4) * (bw + gap)
            c.setFillColor(white)
            c.setStrokeColor(good if i == 0 else border)
            c.setLineWidth(1.4 if i == 0 else 0.8)
            c.roundRect(bx, top - 70, bw, 70, 6, stroke=1, fill=1)
            sx, al = (bx + bw - 8, "right") if rtl else (bx + 8, "left")
            cap_t, cap_s = fit(cap, bold, 7.5, bw - 16)
            text(sx, top - 16, cap_t, cap_s, bold, muted, al)
            val_t, val_s = fit(val, bold, 15, bw - 16)
            text(sx, top - 38, val_t, val_s, bold, col, al)
            sub_t, sub_s = fit(sub, reg, 8, bw - 16)
            text(sx, top - 56, sub_t, sub_s, reg, muted, al)
        st["y"] = top - 70

        # ---- why #1 leads ----
        ex = explain_lead(ranking, weights)
        section("card_why")
        for line in why_lines(ex):
            wrapped(line, 9.5, ink)
        st["y"] -= 8
        rows = [[crit_label(d["key"]), f"{d['delta']:+.2f}"] for d in ex["deltas"]]
        rows.append([tr("col_total"), f"{ex['diff']:+.2f}"])
        table([(tr("col_criterion"), 300, "start"), (tr("why_col_points"), W - 2 * M - 300, "center")], rows)

        # ---- recommendations (from the same calculation) ----
        section("pdf_sec_recs")
        for it in build_recommendations(ranking, weights, stats, equal):
            wrapped("- " + it["text"], 9.5, warn if it["level"] == "warn" else ink)
        st["y"] -= 8
        prof = supplier_profiles(ranking, stats, 6)
        wcol = (W - 2 * M - 34 - 140) / 2
        table([(tr("col_rank"), 34, "center"), (tr("col_supplier"), 140, "start"),
               (tr("col_strength"), wcol, "start"), (tr("col_watch"), wcol, "start")],
              [[str(a), b, c_, d] for a, b, c_, d in prof],
              hl={i for i, r in enumerate(prof) if r[0] == 1})

        # ---- weights ----
        section("pdf_sec_weights")
        full = W - 2 * M
        rows = [[crit_label(k), tr("dir_cost" if d == "cost" else "dir_benefit"), f"{fnum(weights[k] * 100, 1)}%"]
                for k, d in CRITERIA]
        rows.append([tr("col_total"), "", f"{fnum(sum(weights.values()) * 100, 1)}%"])
        table([(tr("col_criterion"), 220, "start"), (tr("pdf_col_dir"), 170, "start"),
               (tr("pdf_col_weight"), full - 390, "center")], rows)

        # ---- ranking ----
        section("pdf_sec_ranking")
        cols = ([(tr("col_rank"), 34, "center"), (tr("col_supplier"), full - 34 - 248 - 62, "start")]
                + [(crit_short(k), 62, "center") for k in KEYS] + [(tr("col_total"), 62, "center")])
        rows = [[str(r["rank"]), r["name"]] + [fnum(r['norm'][k], 1) for k in KEYS] + [fnum(r['total'], 2)]
                for r in ranking]
        table(cols, rows, hl={i for i, r in enumerate(ranking) if r["rank"] == 1})

        # ---- statistics ----
        section("pdf_sec_stats")
        rows = [[crit_label(k), fnum(stats[k][0], 2), fmt_num(stats[k][1]), fmt_num(stats[k][2])]
                for k in KEYS]
        table([(tr("col_criterion"), 215, "start"), (tr("col_mean"), 100, "center"),
               (tr("col_min"), 100, "center"), (tr("col_max"), full - 415, "center")], rows)

        # ---- note + method ----
        if equal:
            st["y"] -= 6
            wrapped(tr("note_equal", names=sep.join(crit_label(k) for k in equal),
                       score=f"{EQUAL_SCORE:g}"), 9, warn)
        section("pdf_sec_method")
        for ln in tr("formulas").split("\n"):
            flush(ln, 9, muted)
        footer()
        c.save()
    finally:
        LANG = saved
    return fallback



def build_xlsx(path, ranking, stats, weights, equal):
    """Write the results to an Excel workbook (needs the optional openpyxl library): the ranking table, the
    criteria with their direction (cost / benefit) and weights, and a short summary with the #1 vs #2 gap.
    Headers are always English so the file can be re-used by other tools; it carries the RateVend signature."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
    except ImportError:
        raise MissingLibrary("openpyxl")
    en = lambda key: STRINGS["en"][key]
    dirs = dict(CRITERIA)
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1E293B")
    best_fill = PatternFill("solid", fgColor="DCFCE7")

    def sheet(ws, header, rows, widths, best_rows=()):
        ws.append(header)
        for c in ws[1]:
            c.font, c.fill, c.alignment = head_font, head_fill, Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w
        for r in best_rows:
            for c in ws[r + 2]:
                c.fill = best_fill
                c.font = Font(bold=True)
        ws.freeze_panes = "A2"

    wb = Workbook()
    ws = wb.active
    ws.title = "Ranking"
    crit = [en("crit_" + k) + (" (lower is better)" if dirs[k] == "cost" else " (higher is better)") for k in KEYS]
    sheet(ws, ["Rank", "Supplier"] + crit + [en("rk_" + k) + " score" for k in KEYS] + ["Weighted score"],
          [[r["rank"], r["name"]] + [r["raw"][k] for k in KEYS] + [round(r["norm"][k], 2) for k in KEYS]
           + [round(r["total"], 2)] for r in ranking],
          [7, 26] + [22] * 4 + [14] * 4 + [16], best_rows=[i for i, r in enumerate(ranking) if r["rank"] == 1])
    ws.row_dimensions[1].height = 34
    ws2 = wb.create_sheet("Criteria & weights")
    sheet(ws2, ["Criterion", "Type", "Direction", "Weight %", "Mean", "Min", "Max"],
          [[en("crit_" + k), "Cost" if dirs[k] == "cost" else "Benefit",
            "Lower is better" if dirs[k] == "cost" else "Higher is better", round(weights[k] * 100, 2),
            round(stats[k][0], 2), stats[k][1], stats[k][2]] for k in KEYS], [26, 10, 18, 11, 10, 10, 10])
    ws3 = wb.create_sheet("Summary")
    best, second = ranking[0], ranking[1]
    sheet(ws3, ["Item", "Value"],
          [["Winner", best["name"]], ["Winner score", round(best["total"], 2)], ["Second place", second["name"]],
           ["Second score", round(second["total"], 2)],
           ["Gap #1 vs #2 (points)", round(best["total"] - second["total"], 2)],
           ["Suppliers evaluated", len(ranking)], ["Criteria", len(KEYS)],
           ["Generated", datetime.datetime.now().strftime("%Y-%m-%d %H:%M")],
           ["Report by", BRAND + " \u2014 Developed by Emad Aljuaid"]], [26, 44])
    wb.properties.creator = "Emad Aljuaid"
    wb.properties.title = BRAND + " - " + STRINGS["en"]["pdf_title"]
    wb.save(path)


OVERVIEW_COLS = (63, 77, 46)   # width shares of the Overview columns: suppliers | ranking | winner + why
GLIDE_MS = 16                  # one scroll move per frame while a gesture is gliding
WHEEL_STEP_PX = 60            # pixels per wheel notch (Linux Button-4/5) 
SENS_CHALLENGERS = 5000      # suppliers behind #1 that are checked for the weight-sensitivity analysis
NARROW_GAP = 2.0             # points: below this the top two are "close competitors"


def cost_performance_points(ranking, weights):
    """Cost-vs-performance map: every supplier gets two 0-100 coordinates, both 'higher is better'.
      x = cost & risk side  : weighted mean of the normalised scores of the COST criteria (money, time, defects)
      y = performance side  : weighted mean of the normalised scores of the BENEFIT criteria (on-time ...)
    The groups follow the current Cost / Benefit switches. A side with no criterion falls back to the total score.
    Returns {"x_keys", "y_keys", "points": [{"name", "rank", "x", "y", "total"}]}."""
    dirs = dict(CRITERIA)
    xk = [k for k in KEYS if dirs[k] == "cost"]
    yk = [k for k in KEYS if dirs[k] == "benefit"]

    def side(r, keys):
        if not keys:
            return r["total"]
        tw = sum(weights[k] for k in keys)
        if tw <= 0:
            return sum(r["norm"][k] for k in keys) / len(keys)
        return sum(weights[k] * r["norm"][k] for k in keys) / tw
    return {"x_keys": xk, "y_keys": yk,
            "points": [{"name": r["name"], "rank": r["rank"], "x": side(r, xk), "y": side(r, yk), "total": r["total"]}
                       for r in ranking]}


def weight_sensitivity(ranking, weights, limit=SENS_CHALLENGERS):
    """How much must ONE weight change (the other three are rescaled so the sum stays 1) before #1 loses first place?
    The score difference between the leader and a challenger is a straight line in that change t, so the exact
    flip point is found in one pass: O(criteria x suppliers), no re-ranking.
    Returns [{"key", "up": (t, challenger) | None, "down": (t, challenger) | None}] - t = relative change of the
    weight (0.25 = 25 %)."""
    if len(ranking) < 2:
        return []
    lead, out = ranking[0], []
    for k in KEYS:
        wk = weights[k]
        if wk <= 0 or wk >= 1:
            continue
        up = down = None
        for s_ in ranking[1:limit + 1]:
            a = lead["total"] - s_["total"]                       # >= 0: how far ahead the leader is
            dk = lead["norm"][k] - s_["norm"][k]
            b = wk * (dk - (a - wk * dk) / (1 - wk))              # slope of the difference per unit of t
            if abs(b) < 1e-12:
                continue
            t = -a / b
            if b < 0 and t <= 1 / wk - 1:                         # weight raised (it can reach at most 100 %)
                if up is None or t < up[0]:
                    up = (t, s_["name"])
            elif b > 0 and t > -1:                                # weight lowered (it cannot go below 0)
                if down is None or -t < down[0]:
                    down = (-t, s_["name"])
        out.append({"key": k, "up": up, "down": down})
    return out


def build_recommendations(ranking, weights, stats, equal):
    """Short text recommendations from the ACTUAL calculation, in the current language:
    [{"level": "ok" | "info" | "warn", "text": str}]. Used by the Recommendations tab and the PDF report."""
    if len(ranking) < 2:
        return []
    lead, second = ranking[0], ranking[1]
    gap = lead["total"] - second["total"]
    items = []
    if gap < TIE_EPS:
        items.append({"level": "warn", "text": tr("rec_tie", name=lead["name"], second=second["name"],
                                                   score=fnum(lead["total"], 2))})
    else:
        text = tr("rec_leader", name=lead["name"], score=fnum(lead["total"], 2), gap=fnum(gap, 2),
                  second=second["name"])
        if gap < NARROW_GAP:
            text += " " + tr("rec_narrow", limit=f"{NARROW_GAP:g}")
        items.append({"level": "ok" if gap >= 5 else "info" if gap >= NARROW_GAP else "warn", "text": text})
    # how fragile is the first place?
    flips = [(f[d][0], f["key"], d, f[d][1]) for f in weight_sensitivity(ranking, weights)
             for d in ("up", "down") if f[d] is not None]
    sens_level = "ok"
    if gap >= TIE_EPS:
        if not flips:
            items.append({"kind": "sens", "level": "ok", "text": tr("rec_sens_none", name=lead["name"])})
        else:
            t, key, d, who = min(flips)
            pct = max(1, int(round(t * 100)))
            sens_level = "ok" if pct >= 50 else "info" if pct >= 20 else "warn"
            label = tr({"ok": "rec_lbl_stable", "info": "rec_lbl_mid", "warn": "rec_lbl_sens"}[sens_level])
            w0 = weights[key]
            w1 = w0 * (1 + t if d == "up" else 1 - t)
            items.append({"kind": "sens", "level": sens_level, "text": tr("rec_sens", label=label, name=lead["name"], crit=crit_label(key),
                                                          dir=tr("rec_up" if d == "up" else "rec_down"), pct=pct,
                                                          w0=fnum(w0, 2), w1=fnum(w1, 2), challenger=who)})
    # the leader's strongest / weakest criterion
    best_k = max(KEYS, key=lambda k: lead["norm"][k])
    worst_k = min(KEYS, key=lambda k: lead["norm"][k])
    ws = lead["norm"][worst_k]
    if ws >= 60:
        items.append({"level": "ok", "text": tr("rec_profile_clean", name=lead["name"], ws=fnum(ws, 0))})
    else:
        mean = stats[worst_k][0]
        items.append({"level": "info", "text": tr("rec_profile", name=lead["name"], best=crit_label(best_k),
                                                  bs=fnum(lead["norm"][best_k], 0), worst=crit_label(worst_k),
                                                  ws=fnum(ws, 0), raw=fmt_num(lead["raw"][worst_k]),
                                                  avg=fnum(mean, 2))})
    # who is best on each criterion (and what that supplier gives up elsewhere)
    dirs = dict(CRITERIA)
    own = []
    for k in KEYS:
        pick = (min if dirs[k] == "cost" else max)(ranking, key=lambda r: r["raw"][k])
        if pick is lead or pick["raw"][k] == lead["raw"][k]:
            own.append(crit_label(k))
        else:
            items.append({"level": "info", "text": tr("rec_best_on", crit=crit_label(k), name=pick["name"],
                                                      raw=fmt_num(pick["raw"][k]), rank=pick["rank"])})
    if own:
        sep = list_sep()
        items.append({"level": "ok", "text": tr("rec_leader_best", name=lead["name"], crits=sep.join(own))})
    if equal:
        sep = list_sep()
        items.append({"level": "info", "text": tr("rec_equal", crits=sep.join(crit_label(k) for k in equal))})
    if gap < NARROW_GAP or sens_level == "warn":
        items.append({"level": "warn", "text": tr("rec_action_check", name=lead["name"], second=second["name"])})
    else:
        items.append({"level": "ok", "text": tr("rec_action_ok", name=lead["name"], second=second["name"])})
    return items


def supplier_profiles(ranking, stats, limit=8):
    """One row per supplier (best `limit`): rank, name, strongest criterion, and the criterion to watch
    (lowest score, with its real value compared to the average)."""
    rows = []
    for r in ranking[:limit]:
        bk = max(KEYS, key=lambda k: r["norm"][k])
        wk = min(KEYS, key=lambda k: r["norm"][k])
        mean = stats[wk][0]
        delta = (r["raw"][wk] - mean) / mean * 100 if mean else 0.0
        rows.append((r["rank"], r["name"],
                     tr("profile_strong", crit=crit_short(bk), s=fnum(r["norm"][bk], 0)),
                     tr("profile_watch", crit=crit_short(wk), raw=fmt_num(r["raw"][wk]), d=f"{delta:+.0f}%")))
    return rows

# =====================================================================
# 5) Themes  (الألوان: فاتح / داكن)
#    P is the CURRENT palette; widgets read their colors from it when they are built.
#    A theme change re-colours the existing widgets in place (SupplierApp._restyle).
# =====================================================================
THEMES = {
    "light": dict(
        topbar="#ffffff", footer_bg="#e8eef7",
        footer_fg="#0f172a", footer_muted="#475569",
        footer_ok="#15803d",
        content="#f1f5f9", card="#ffffff", border="#dbe3ee", text="#0f172a", muted="#64748b",
        zebra="#f8fafc", accent="#2563eb", accent_dark="#1d4ed8", link="#2563eb",
        good="#16a34a", warn="#b45309", danger="#dc2626", danger_dark="#b91c1c",
        input_bg="#ffffff", input_border="#cbd5e1", btn_bg="#e2e8f0", btn_active="#cbd5e1",
        outline_bg="#ffffff", outline_active="#eff6ff", head_bg="#f1f5f9", head_fg="#64748b",
        best_row="#dcfce7", sel="#dbeafe", note_bg="#fff7ed", note_border="#fed7aa",
        note_fg="#b45309", track="#e2e8f0", cmp_a="#dbeafe", cmp_b="#ffe8cc",
        seg_bg="#eef2f7", scroll="#cbd5e1", scroll_trough="#f1f5f9",
        chip_pos="#dcfce7", chip_neg="#fee2e2",
        logo_variant="light", on_accent="#ffffff",
        info_bg="#dbeafe", info_fg="#1d4ed8", info_hover="#2563eb", info_hover_fg="#ffffff", badge_fg="#ffffff"),
    "dark": dict(
        topbar="#0f1a2e", footer_bg="#0a1322",
        footer_fg="#e2e8f0", footer_muted="#94a3b8",
        footer_ok="#4ade80",
        content="#0b1220", card="#131d30", border="#24324b", text="#e5e9f0", muted="#94a3b8",
        zebra="#17233a", accent="#3b82f6", accent_dark="#2563eb", link="#60a5fa",
        good="#4ade80", warn="#fbbf24", danger="#b91c1c", danger_dark="#991b1b",
        input_bg="#0d1729", input_border="#2f4062", btn_bg="#1f2d47", btn_active="#2c3d5e",
        outline_bg="#131d30", outline_active="#1c2a45", head_bg="#1a2842", head_fg="#9fb0c8",
        best_row="#14532d", sel="#1e3a8a", note_bg="#3a2a10", note_border="#7c4a12",
        note_fg="#fbbf24", track="#24324b", cmp_a="#1e3a5f", cmp_b="#5a3a12",
        seg_bg="#16233a", scroll="#2f4062", scroll_trough="#0f1a2e",
        chip_pos="#14532d", chip_neg="#5b1f1f",
        logo_variant="dark", on_accent="#ffffff",
        info_bg="#1e3a5f", info_fg="#93c5fd", info_hover="#3b82f6", info_hover_fg="#ffffff", badge_fg="#052e16"),
}
class Color(str):
    """A palette colour that remembers its palette role ('card', 'accent', ...). Widgets built with it can be
    re-coloured IN PLACE when the theme changes (see _install_role_tracking / SupplierApp._restyle)."""
    def __new__(cls, value, role):
        obj = super().__new__(cls, value)
        obj.role = role
        return obj


class FontFamily(str):
    """The UI font family name; widgets built with (FONT, size, style) remember it as a role."""


def _themed(name):
    return {k: Color(v, k) for k, v in THEMES[name].items()}


P = _themed("light")
FONT = FontFamily("Segoe UI")                       # default Windows font
# The printed report is always light (paper), whatever theme the window uses.
PDF_COLORS = dict(ink="#0f172a", muted="#64748b", accent="#2563eb", good="#16a34a", warn="#b45309",
                  border="#dbe3ee", headbg="#eef2f7", zebra="#f8fafc", bestbg="#dcfce7", band_text="#dbeafe")
CRIT_COLORS = {"unit_cost": "#3b82f6", "lead_time_days": "#8b5cf6",          # neutral hues: identify a criterion,
               "defect_rate_pct": "#06b6d4", "on_time_pct": "#f59e0b"}          # never "good" (green) / "bad" (red)


def set_theme(name):
    """Switch the current palette ('light' or 'dark'). Unknown names are ignored."""
    if name in THEMES:
        P.clear()
        P.update(_themed(name))


def a_start():
    """Anchor of text at the START of a line: left for English, right for Arabic."""
    return "e" if is_rtl() else "w"


def s_start():
    return "right" if is_rtl() else "left"


def s_end():
    return "left" if is_rtl() else "right"


def j_start():
    return "right" if is_rtl() else "left"


def mirror(i, n):
    """Column/position index i of n items, mirrored in Arabic (right-to-left) layout."""
    return n - 1 - i if is_rtl() else i


# =====================================================================
# 5b) Arabic on screen  (عرض العربية في tkinter)
#     Tk 8.6 on Windows / Linux does NOT join Arabic letters and does NOT reverse right-to-left
#     text: it draws separate, left-to-right letters (that is the "broken Arabic" problem).
#     At start-up the program measures whether this Tk can do it; if it cannot, every Arabic
#     text shown in a widget goes through D() which joins the letters and puts them in visual
#     order (the same shaper that the PDF report uses). Where Tk can do it by itself (e.g. some
#     macOS builds) D() leaves the text alone. Force it with:  SE_ARABIC_FIX=1  or  SE_ARABIC_FIX=0
# =====================================================================
DISPLAY_FIX = False      # True -> this Tk needs our own Arabic shaping
_TK_DRAWN = False        # True when message boxes are drawn by Tk itself (Linux); Windows/macOS use native ones


FONT_CANDIDATES = ("Segoe UI", "Tahoma", "Arial", "DejaVu Sans", "Noto Sans", "Liberation Sans")


FONT_CHOICES = ("Segoe UI", "Tahoma", "Arial", "Calibri")     # offered in the Font list (if installed)
FONT_CHOICE = "system"                                        # "system" = automatic choice below


def installed_fonts(root):
    try:
        return {f.lower(): f for f in tkfont.families(root)}
    except tk.TclError:
        return {}


def font_options(root):
    """[(value, label)]: 'system' first, then the choices that are really installed on this computer."""
    have = installed_fonts(root)
    return [("system", T("font_system"))] + [(n, n) for n in FONT_CHOICES if n.lower() in have]


def pick_font(root, choice="system"):
    """
    Set the UI font used by every widget. choice='system' picks the best default that has Arabic glyphs
    (Segoe UI > Tahoma > Arial on Windows, DejaVu/Noto/Liberation on Linux); otherwise the named font is used
    when installed. Tk's named default fonts are updated too so ttk entries/tables/combos match.
    """
    global FONT, FONT_CHOICE
    have = installed_fonts(root)
    if choice != "system" and choice.lower() in have:
        FONT, FONT_CHOICE = FontFamily(have[choice.lower()]), have[choice.lower()]
    else:
        FONT_CHOICE = "system"
        for name in FONT_CANDIDATES:
            if name.lower() in have:
                FONT = FontFamily(have[name.lower()])
                break
    for named in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont", "TkFixedFont"):
        try:
            tkfont.nametofont(named, root=root).configure(family=FONT)
        except tk.TclError:
            pass


# ---------- small settings file next to the script (theme / language / font) ----------
SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "supplier_evaluation_settings.json")


def load_settings(path=None):
    """Read the saved choices; a missing/corrupt file or unknown values silently give the defaults."""
    out = {"theme": "light", "lang": "en", "font": "system"}
    try:
        with open(path or SETTINGS_FILE, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            if data.get("theme") in THEMES:
                out["theme"] = data["theme"]
            if data.get("lang") in STRINGS:
                out["lang"] = data["lang"]
            if isinstance(data.get("font"), str) and len(data["font"]) < 60:
                out["font"] = data["font"]
    except (OSError, ValueError):
        pass
    return out


def save_settings(theme, lang, font, path=None):
    """Best effort: a read-only folder must never break the program."""
    try:
        with open(path or SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump({"theme": theme, "lang": lang, "font": font}, f, indent=2)
        return True
    except OSError:
        return False


_ROLE_ALIASES = {"bg": "background", "fg": "foreground"}
_orig_options = tk.Misc._options


def _tracking_options(self, cnf, kw=None):
    """Replacement for tkinter's option flattening: remember which palette role / font each widget option uses."""
    try:
        merged = dict(cnf) if isinstance(cnf, dict) else {}
        if kw:
            merged.update(kw)
        roles = self.__dict__.get("_roles")
        for k, v in merged.items():
            k = _ROLE_ALIASES.get(k, k)
            if isinstance(v, Color):
                if roles is None:
                    roles = self.__dict__.setdefault("_roles", {})
                roles[k] = v.role
            elif k == "font" and isinstance(v, (tuple, list)) and v and isinstance(v[0], FontFamily):
                if roles is None:
                    roles = self.__dict__.setdefault("_roles", {})
                roles["font"] = tuple(v[1:])
            elif roles and k in roles:
                del roles[k]                    # a plain value replaced the themed one
    except Exception:
        pass                                    # tracking must never break widget creation
    return _orig_options(self, cnf, kw)


tk.Misc._options = _tracking_options


def fsize(text, base=9):
    """Arabic glyphs are visually smaller than Latin ones: give Arabic text one extra point."""
    return base + 1 if _has_arabic(str(text)) else base


def ui_font(size=9, *style, text=None):
    """THE way to build a widget font: (family, size, style...). With text=..., Arabic text gets one extra point.
    The returned tuple starts with FONT, so the theme/font switcher can re-apply it in place."""
    return (FONT, fsize(text, size) if text is not None else size) + style


def measure_font(widget, size=9, bold=False):
    """A tkinter Font object for measuring text widths in the CURRENT font family."""
    return tkfont.Font(root=widget, family=FONT, size=size, weight="bold" if bold else "normal")


def gloss_label(parent, text, bg, fg, size=9):
    """The small Arabic/English gloss shown beside a title (one extra point when it is Arabic)."""
    return tk.Label(parent, text=text, bg=bg, fg=fg, font=ui_font(size, text=text))


def detect_display_fix(root):
    """Decide once, after the Tk root exists, whether Arabic text must be shaped by us."""
    global DISPLAY_FIX, _TK_DRAWN
    try:
        f = tkfont.Font(root=root, family=FONT, size=12)
        # joined 'بب' (initial + final form) is NOT twice the width of one isolated 'ب' when Tk shapes
        DISPLAY_FIX = abs(f.measure("بب") - 2 * f.measure("ب")) < 0.5
    except tk.TclError:
        DISPLAY_FIX = True
    force = os.environ.get("SE_ARABIC_FIX")
    if force in ("0", "1"):
        DISPLAY_FIX = force == "1"
    try:
        _TK_DRAWN = root.tk.call("tk", "windowingsystem") == "x11"
    except tk.TclError:
        _TK_DRAWN = False


def _has_arabic(text):
    return any("؀" <= c <= "ۿ" for c in text)


def D(text):
    """Display text for a Tk widget: shaped + visually ordered Arabic when needed (line by line)."""
    text = str(text)
    if not DISPLAY_FIX or not _has_arabic(text):
        return text
    return "\n".join(visual(line, is_rtl()) for line in text.split("\n"))


def wrapD(text, chars):
    """Like D(), but wraps long text by itself (Tk cannot wrap reversed Arabic in the right order)."""
    text = str(text)
    if not DISPLAY_FIX or not _has_arabic(text):
        return text
    out = []
    for line in text.split("\n"):
        out.extend((textwrap.wrap(line, chars) if chars else [line]) or [""])
    return "\n".join(visual(line, is_rtl()) for line in out)


def T(_key, **kw):
    """tr() for widgets: the translated text, ready to be drawn by Tk."""
    return D(tr(_key, **kw))


def Gd(key):
    """Other-language copy: kept only for criterion names (they match file columns); titles stay single-language."""
    return D(gloss(key)) if key.startswith("short_") else ""


def Lc(key):
    return D(crit_label(key))


def Ls(key):
    return D(crit_short(key))


def scn_label(sid):
    """Scenario name as shown in the scenario list."""
    return D(scenario_name(sid))


class _MessageBoxes:
    """messagebox wrapper: Windows/macOS use native dialogs (they shape Arabic themselves);
    Tk-drawn dialogs (Linux) get the same shaping + wrapping as the widgets."""

    @staticmethod
    def _fix(text, chars=None):
        return wrapD(text, chars) if (DISPLAY_FIX and _TK_DRAWN) else str(text)

    def _call(self, name, title, text, **kw):
        return getattr(messagebox, name)(self._fix(title), self._fix(text, 56), **kw)

    def showinfo(self, title, text, **kw):
        return self._call("showinfo", title, text, **kw)

    def showwarning(self, title, text, **kw):
        return self._call("showwarning", title, text, **kw)

    def showerror(self, title, text, **kw):
        return self._call("showerror", title, text, **kw)

    def askyesno(self, title, text, **kw):
        return self._call("askyesno", title, text, **kw)


mbox = _MessageBoxes()


def alert(kind, title_key, text_key=None, *, text=None, **fmt):
    """Message box from translation keys: alert("showinfo", "mb_edit_title", "mb_edit_select").
    Pass text=... for a ready-made message instead of a key; extra keywords fill the {placeholders}."""
    return getattr(mbox, kind)(tr(title_key), text if text is not None else tr(text_key, **fmt))


# ---------- brand asset: the RateVend logo (PNG, base64; 52 px for the window, 104 px for the PDF) ----------
LOGO_PNG_B64 = (
    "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"
    "jsDi/wCKJUv6zulPzQAAAABJRU5ErkJggg=="
)

LOGO_PNG_DARK_B64 = (
    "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"
    "DF83AAAAAElFTkSuQmCC"
)

LOGO_PDF_B64 = (
    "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"
)


# =====================================================================
# 6) GUI building blocks
# =====================================================================
_APP = {"main": None}            # the running main window (the explanation cards open inside it)


def show_info(topic, root=None):
    """(i) button action: opens the explanation card INSIDE the main window (see InfoPanel)."""
    root = root or _APP["main"]
    if root is not None:
        InfoPanel.open(root, topic)


class Logo(tk.Canvas):
    """The RateVend mark: the designer's own logo (PNG embedded in this file, background removed).
    It adapts to the theme: the original colours on the light theme, a brightened version (same drawing, lifted
    brightness) on the dark theme - no tile, it sits directly on the bar."""
    PAD = 4

    def __init__(self, parent, bg):
        self._imgs = {"light": tk.PhotoImage(master=parent, data=LOGO_PNG_B64),
                      "dark": tk.PhotoImage(master=parent, data=LOGO_PNG_DARK_B64)}   # (references kept on purpose)
        img = self._imgs["light"]
        super().__init__(parent, width=img.width() + 2 * self.PAD + 4, height=img.height() + 2 * self.PAD,
                         bg=bg, highlightthickness=0)
        self.redraw()

    def redraw(self):
        self.delete("all")
        self.create_image(int(self.cget("width")) // 2, int(self.cget("height")) // 2,
                          image=self._imgs[str(P["logo_variant"])])


# ---- smooth (anti-aliased) round shapes -------------------------------------------------------------------
# Tk's Canvas draws ovals / arcs / round caps WITHOUT anti-aliasing, so they look jagged. Every curved shape of
# the interface is therefore drawn as a tiny image whose edge pixels are blended (4x4 sub-samples per edge pixel)
# between the shape colour and the colour behind it. Only the pixels of the curved corners are sampled (flat
# areas are one colour), and each image is cached by (size, colours), so a redraw is cheap.
UI_SCALE = 1.0                      # 1.0 at 96 dpi; set from Tk's screen scaling when the window is created
_AA = 4                             # sub-samples per axis for an edge pixel


def wrap_to(container, labels, frac, margin, minimum=160, after=None):
    """Keep the wrap length of `labels` at `frac` of the CONTAINER's width (minus a margin). Deriving it from a fixed
    ancestor - never from the label's own card - means a wrap change can not resize the card and trigger itself again."""
    def apply(e):
        w = max(minimum, int(e.width * frac) - margin)
        for lbl in labels:
            if abs(int(float(lbl.cget("wraplength"))) - w) >= 4:
                lbl.config(wraplength=w)
        if after:
            after()
    bind_resize(container, apply)


SCROLLING = {"busy": False}      # True while a wheel / touchpad gesture is moving the page: repaints wait for it to stop


def bind_resize(widget, fn):
    """Call fn(event) only when the widget's SIZE changed. Tk also sends <Configure> when a widget merely moves
    (every step of a page scroll moves all the widgets inside the scroll area), and that must not trigger any
    re-layout or repaint - scrolling stays a pure yview change."""
    last = [None]
    def handler(e):
        size = (e.width, e.height)
        if size != last[0]:
            last[0] = size
            return fn(e)
    widget.bind("<Configure>", handler, add="+")


def sc(n):
    """A size in pixels scaled to the screen density (never below 1)."""
    return max(1, int(round(n * UI_SCALE)))


def _rgb(widget, color):
    r, g, b = widget.winfo_rgb(str(color))
    return (r >> 8, g >> 8, b >> 8)


def _hexc(c):
    return "#%02x%02x%02x" % (int(c[0] + .5), int(c[1] + .5), int(c[2] + .5))


def _aa_cache(widget):
    root = widget._root()
    if not hasattr(root, "_aa_images"):
        root._aa_images = {}
    return root._aa_images


def _photo(widget, rows):
    """rows: list of lists of '#rrggbb' -> PhotoImage."""
    img = tk.PhotoImage(master=widget, width=len(rows[0]), height=len(rows))
    img.put(" ".join("{" + " ".join(r) + "}" for r in rows))
    return img


def aa_rect_pixels(w, h, r, fill, border, bg):
    """Rows of '#rrggbb' of a w x h rounded rectangle (radius r, 1 px border when `border` is given) on `bg`.
    fill / border / bg are (r, g, b) tuples."""
    r = min(r, w / 2, h / 2)
    S, n = _AA, _AA * _AA
    rows = []
    mirror_ok = float(r).is_integer()                  # the four corners are mirror images: sample one, reuse it
    corner = {}

    def sample(x, y, cx, cy):
        acc = [0.0, 0.0, 0.0]
        for j in range(S):
            py = y + (j + .5) / S - cy
            for i in range(S):
                d = math.hypot(x + (i + .5) / S - cx, py)
                c = bg if d > r else (fill if (border is None or d <= r - 1) else border)
                acc[0] += c[0]; acc[1] += c[1]; acc[2] += c[2]
        return _hexc((acc[0] / n, acc[1] / n, acc[2] / n))
    for y in range(h):
        row = []
        for x in range(w):
            if (x < r or x >= w - r) and (y < r or y >= h - r):          # curved corner: sample the edge
                if mirror_ok:
                    mx_, my_ = (x if x < r else w - 1 - x), (y if y < r else h - 1 - y)
                    if (mx_, my_) not in corner:
                        corner[(mx_, my_)] = sample(mx_, my_, r, r)
                    row.append(corner[(mx_, my_)])
                else:
                    row.append(sample(x, y, (r if x < r else w - r), (r if y < r else h - r)))
            else:
                edge = x == 0 or y == 0 or x == w - 1 or y == h - 1
                row.append(_hexc(border if (border is not None and edge) else fill))
        rows.append(row)
    return rows


def aa_image(widget, w, h, r, fill, bg, border=None):
    """Cached anti-aliased rounded-rectangle image (a circle when w == h == 2r, a pill when r == h / 2)."""
    key = ("rr", w, h, r, str(fill), str(bg), str(border))
    cache = _aa_cache(widget)
    if key not in cache:
        cache[key] = _photo(widget, aa_rect_pixels(w, h, r, _rgb(widget, fill), _rgb(widget, border) if border else None,
                                                   _rgb(widget, bg)))
    return cache[key]


def _png_rgba(w, h, rows):
    """Minimal PNG writer (8-bit RGBA): rows = list of [(r, g, b, a), ...]. Tk reads the alpha channel."""
    import struct, zlib

    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xffffffff)
    raw = b"".join(b"\x00" + b"".join(bytes(px) for px in row) for row in rows)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b""))


def aa_dot(widget, d, fill, ring=None, ring_w=1.6):
    """Cached anti-aliased round dot with a TRUE alpha edge (so it sits cleanly on grids and tinted areas).
    `ring` = optional outline colour of width ring_w px."""
    key = ("dot", d, str(fill), str(ring), ring_w)
    cache = _aa_cache(widget)
    if key not in cache:
        import base64
        fc = _rgb(widget, fill)
        rc = _rgb(widget, ring) if ring else fc
        S, r = _AA, d / 2
        rows = []
        for y in range(d):
            row = []
            for x in range(d):
                n_f = n_r = 0
                for j in range(S):
                    for i in range(S):
                        dist = math.hypot(x + (i + .5) / S - r, y + (j + .5) / S - r)
                        if dist <= r - (ring_w if ring else 0):
                            n_f += 1
                        elif dist <= r:
                            n_r += 1
                tot = n_f + n_r
                if tot == 0:
                    row.append((0, 0, 0, 0))
                else:
                    col = [(fc[c_] * n_f + rc[c_] * n_r) / tot for c_ in range(3)]
                    row.append((int(col[0]), int(col[1]), int(col[2]), round(255 * tot / (S * S))))
            rows.append(row)
        cache[key] = tk.PhotoImage(master=widget, data=base64.b64encode(_png_rgba(d, d, rows)))
    return cache[key]


def aa_corner_tiles(widget, r, fill, border, bg):
    """The four r x r corner images (top-left, top-right, bottom-left, bottom-right) of a card."""
    key = ("corners", r, str(fill), str(border), str(bg))
    cache = _aa_cache(widget)
    if key not in cache:
        rows = aa_rect_pixels(2 * r, 2 * r, r, _rgb(widget, fill), _rgb(widget, border), _rgb(widget, bg))
        cache[key] = [_photo(widget, [row[x0:x0 + r] for row in rows[y0:y0 + r]])
                      for y0, x0 in ((0, 0), (0, r), (r, 0), (r, r))]
    return cache[key]


def _in_pill(px, py, x1, r):
    """True when the point lies inside the pill [0, x1] x [0, 2r] (radius r) - shared by the AA bar images."""
    if px < 0 or px > x1:
        return False
    cx = min(max(px, r), x1 - r)
    return math.hypot(px - cx, py - r) <= r


def aa_segbar_image(widget, w, h, segs, track, bg, rtl):
    """Cached image of a pill bar made of coloured segments: `segs` = [(length_px, colour)], drawn from the start over a
    pill-shaped track. The coloured part is a pill too (rounded at both ends)."""
    bounds, acc, cols_ = [], 0.0, []
    for ln, col in segs:
        acc += max(0.0, ln)
        bounds.append(int(round(acc)))
        cols_.append(str(col))
    L = min(w, bounds[-1] if bounds else 0)
    key = ("seg", w, h, tuple(bounds), tuple(cols_), str(track), str(bg), rtl)
    cache = _aa_cache(widget)
    if key in cache:
        return cache[key]
    bgc, trc = _rgb(widget, bg), _rgb(widget, track)
    rgbs = [_rgb(widget, c) for c in cols_]
    r, S = h / 2, _AA

    def seg_of(x):
        for i, b in enumerate(bounds):
            if x < b:
                return i
        return len(bounds) - 1

    def pixel(x, y):
        ct = cf = 0
        for j in range(S):
            for i in range(S):
                px, py = x + (i + .5) / S, y + (j + .5) / S
                ct += _in_pill(px, py, w, r)
                cf += L > 0 and _in_pill(px, py, L, r)
        n = S * S
        a, b = ct / n, cf / n
        fc = rgbs[seg_of(x)] if rgbs else trc
        c1 = [bgc[k] + (trc[k] - bgc[k]) * a for k in range(3)]
        return _hexc([c1[k] + (fc[k] - c1[k]) * b for k in range(3)])

    flat, cols = {}, []
    for x in range(w):
        if x < r or x >= w - r or (L > 0 and L - r - 1 <= x <= L):
            cols.append([pixel(x, y) for y in range(h)])
        else:
            k = (x < L, seg_of(x))
            if k not in flat:
                flat[k] = [pixel(x, y) for y in range(h)]
            cols.append(flat[k])
    if rtl:
        cols.reverse()
    cache[key] = _photo(widget, [[c[y] for c in cols] for y in range(h)])
    return cache[key]


def aa_bar_image(widget, w, h, frac, track, fill, bg, rtl):
    """Cached image of a pill-shaped progress bar: track over the whole width, fill over `frac` of it."""
    L = 0 if frac <= 0 else max(int(w * frac), h)
    key = ("bar", w, h, L, str(track), str(fill), str(bg), rtl)
    cache = _aa_cache(widget)
    if key in cache:
        return cache[key]
    bgc, trc, flc = _rgb(widget, bg), _rgb(widget, track), _rgb(widget, fill)
    r, S = h / 2, _AA

    def pixel(x, y):
        ct = cf = 0
        for j in range(S):
            for i in range(S):
                px, py = x + (i + .5) / S, y + (j + .5) / S
                ct += _in_pill(px, py, w, r)
                cf += L > 0 and _in_pill(px, py, L, r)
        n = S * S
        a, b = ct / n, cf / n
        c1 = [bgc[k] + (trc[k] - bgc[k]) * a for k in range(3)]
        return _hexc([c1[k] + (flc[k] - c1[k]) * b for k in range(3)])

    flat = {}                                                        # columns away from the round ends: one colour
    cols = []
    for x in range(w):
        special = x < r or x >= w - r or (L > 0 and L - r - 1 <= x <= L)
        if special:
            cols.append([pixel(x, y) for y in range(h)])
        else:
            k = L > 0 and x < L
            if k not in flat:
                flat[k] = [pixel(x, y) for y in range(h)]
            cols.append(flat[k])
    if rtl:
        cols.reverse()
    cache[key] = _photo(widget, [[c[y] for c in cols] for y in range(h)])
    return cache[key]


class InfoDot(tk.Canvas):
    """Small round (i) badge (20 px). Hover: it lights up, the pointer becomes a hand and a short tooltip appears;
    a click opens the full explanation window."""
    SIZE = 20

    def __init__(self, parent, topic, bg):
        self.SIZE = sc(InfoDot.SIZE)                       # follows the screen density
        super().__init__(parent, width=self.SIZE, height=self.SIZE, bg=bg, highlightthickness=0)
        self.topic, self._hover, self._tip, self._job = topic, False, None, None
        self.bind("<Enter>", self._enter)
        self.bind("<Leave>", self._leave)
        self.bind("<Button-1>", self._click)
        self.redraw()

    def redraw(self):
        fill, ink = ((P["info_hover"], P["info_hover_fg"]) if self._hover else (P["info_bg"], P["info_fg"]))
        self.delete("all")
        n = self.SIZE
        self._img = aa_image(self, n, n, n / 2, fill, self.cget("bg"), border=P["info_fg"])   # smooth circle
        self.create_image(0, 0, anchor="nw", image=self._img)
        self.create_text(n // 2, n // 2 + 1, text="i", fill=str(ink), font=ui_font(9, "bold italic"))

    def _enter(self, _e):
        self._hover = True
        self.configure(cursor="hand2")
        self.redraw()
        self._job = self.after(450, self._show_tip)

    def _leave(self, _e):
        self._hover = False
        self.configure(cursor="")
        self.redraw()
        self._hide_tip()

    def _click(self, _e):
        self._hide_tip()
        show_info(self.topic, self.winfo_toplevel())

    def _show_tip(self):
        self._job = None
        if self._tip is not None or not self.winfo_exists():
            return
        text = tr("info_" + self.topic + "_what")
        tip = self._tip = tk.Toplevel(self)
        tip.wm_overrideredirect(True)
        tk.Label(tip, text=wrapD(text, 44), bg=P["card"], fg=P["text"], justify=j_start(), padx=10, pady=6,
                 font=ui_font(9, text=text), wraplength=320, highlightthickness=1,
                 highlightbackground=P["border"]).pack()
        tip.update_idletasks()
        x = self.winfo_rootx() + ((-tip.winfo_reqwidth() - 6) if is_rtl() else self.SIZE + 6)
        tip.geometry(f"+{x}+{self.winfo_rooty() + self.SIZE + 4}")

    def _hide_tip(self):
        try:
            if self._job is not None:
                self.after_cancel(self._job)
            if self._tip is not None:
                self._tip.destroy()
        except tk.TclError:
            pass
        self._job = self._tip = None


class ThinBar(tk.Canvas):
    """Thin rounded bar showing a fraction 0..1 (the share of one weight): pill-shaped track and fill, drawn as ONE
    anti-aliased image (see aa_bar_image) that is replaced when the width, the share or the colours change."""
    def __init__(self, parent, color, height=6, bg_role="card"):
        super().__init__(parent, height=sc(height), bg=P[bg_role], highlightthickness=0)
        self.color, self.frac = color, 0.0
        self._item = self.create_image(0, 0, anchor="nw")
        self._job, self._drawn = None, False
        bind_resize(self, self._on_size)
        self.bind("<Destroy>", lambda e: e.widget is self and self._cancel_job())

    def set(self, frac):
        frac = min(1.0, max(0.0, frac))
        if frac != self.frac:
            self.frac = frac
            self.redraw()

    def _on_size(self, _e):
        if not self._drawn:
            return self.redraw()
        if self._job is None:                                  # a resize drag costs one repaint, not one per step
            self._job = self.after(60, self._settled)

    def _cancel_job(self):
        if self._job is not None:
            try:
                self.after_cancel(self._job)
            except tk.TclError:
                pass
            self._job = None

    def _settled(self):
        self._job = None
        try:
            self.redraw()
        except tk.TclError:
            pass

    def redraw(self):
        w, h = self.winfo_width(), int(self.cget("height"))
        if w <= h:
            return
        self._drawn = True
        self._img = aa_bar_image(self, w, h, self.frac, P["track"], self.color, self.cget("bg"), is_rtl())
        self.itemconfigure(self._item, image=self._img)


class SegControl(tk.Canvas):
    """Segmented switch (Light | Dark, English | العربية) drawn with smooth rounded shapes: a rounded track and a
    rounded highlight on the selected segment (anti-aliased images, see aa_image)."""
    def __init__(self, parent, options, current, command, bg, enabled=None, blocked=None, size=9):
        self.options, self.current, self.command = options, current, command
        self.enabled = None if enabled is None else set(enabled)       # None = all segments usable
        self.blocked, self.size = blocked, size                         # blocked(): a disabled segment was clicked
        f = measure_font(parent, size, bold=True)
        self.seg_w = max(f.measure(label) for _, label in options) + sc(30 + 4 * (size - 9))
        self.pad, self.seg_h = sc(3), sc(24 + 3 * (size - 9))
        super().__init__(parent, width=self.seg_w * len(options) + 2 * self.pad, height=self.seg_h + 2 * self.pad,
                         bg=bg, highlightthickness=0, cursor="hand2")
        self.bind("<Button-1>", self._click)
        self.redraw()

    def _click(self, e):
        i = int((e.x - self.pad) // self.seg_w)
        if 0 <= i < len(self.options) and self.options[i][0] != self.current:
            value = self.options[i][0]
            if self.enabled is not None and value not in self.enabled:
                return self.blocked() if self.blocked else None
            self.command(value)

    def set_state(self, current, enabled):
        """Change the selected / usable segments (redraws only when something changed)."""
        enabled = None if enabled is None else set(enabled)
        if current != self.current or enabled != self.enabled:
            self.current, self.enabled = current, enabled
            self.redraw()

    def redraw(self):
        self.delete("all")
        W, H, pad = int(self.cget("width")), int(self.cget("height")), self.pad
        self._track = aa_image(self, W, H, sc(8), P["seg_bg"], self.cget("bg"), border=P["input_border"])
        self.create_image(0, 0, anchor="nw", image=self._track)
        self._sel = aa_image(self, self.seg_w, self.seg_h, sc(6), P["accent"], P["seg_bg"])
        for i, (value, label) in enumerate(self.options):
            x = pad + i * self.seg_w
            on = value == self.current
            if on:
                self.create_image(x, pad, anchor="nw", image=self._sel)
            off = self.enabled is not None and value not in self.enabled
            self.create_text(x + self.seg_w // 2, H // 2, text=label, font=ui_font(self.size, "bold", text=label),
                             fill=str(P["on_accent"] if on else P["muted"] if off else P["text"]))


class ChartCanvas(tk.Canvas):
    """Canvas of the Expanded Charts tab. `painter(canvas)` draws it; painting is debounced (resize storms cost one
    paint) and happens as soon as the charts tab is the active one and the canvas has its size - also for charts that
    are still scrolled out of view, so every chart is ready when the user reaches it (the tab is hidden: marked dirty)."""
    def __init__(self, parent, painter, gate=None):
        self.gate = gate or (lambda: True)
        super().__init__(parent, bg=P["card"], highlightthickness=0, height=10)
        self.painter, self._job, self.dirty = painter, None, True
        bind_resize(self, lambda e: self.schedule())
        self.bind("<Map>", lambda e: self.dirty and self.schedule())     # shown after its size was already known
        self.bind("<Destroy>", self._on_destroy)

    def _on_destroy(self, e):
        if e.widget is self and self._job is not None:
            try:
                self.after_cancel(self._job)
            except tk.TclError:
                pass
            self._job = None

    def schedule(self):
        self.dirty = True
        if self._job is None and self.winfo_width() > 50 and self.gate():        # size known = laid out (also while scrolled out of view)
            self._job = self.after(60, self.paint)

    def paint(self):
        self._job = None
        if not (self.winfo_exists() and self.winfo_width() > 50 and self.gate()):
            return
        if SCROLLING["busy"]:                                   # never paint in the middle of a scroll gesture
            self._job = self.after(120, self.paint)
            return
        self.dirty = False
        self.painter(self)
        self.after_idle(lambda: self.winfo_exists() and self.event_generate("<<ChartPainted>>"))
        self.event_generate("<<Painted>>")                      # the painter may have changed the canvas height

    def clear(self):
        self.delete("all")
        self.dirty = True

    def redraw(self):                                           # after a theme change
        self.schedule()


class StackBar(tk.Canvas):
    """One bar split into coloured segments (the relative size of the weights). One rectangle per segment,
    created once; set(values) only moves them."""
    def __init__(self, parent, colors, height=10):
        super().__init__(parent, height=height, bg=P["track"], highlightthickness=0)
        self._vals, self._wpx = [0.0] * len(colors), 0
        self._items = [self.create_rectangle(0, 0, 0, 0, width=0, fill=c, state="hidden") for c in colors]
        bind_resize(self, lambda e: self.set(self._vals, force=True))

    def set(self, vals, force=False):
        w = max(self.winfo_width(), 50)
        if not force and list(vals) == self._vals and w == self._wpx:
            return
        self._vals, self._wpx = list(vals), w
        total, x, h = sum(vals), 0.0, int(self.cget("height"))
        for item, v in zip(self._items, vals):
            if total > 0 and v > 0:
                seg = w * v / total
                self.coords(item, x, 0, x + seg, h)
                self.itemconfigure(item, state="normal")
                x += seg
            else:
                self.itemconfigure(item, state="hidden")


class RoundedBG(tk.Canvas):
    """Rounded-rectangle background (fill + 1 px border) for a card. It sits UNDER the card's content and fills
    its cell. The straight parts are 2 rectangles + 4 lines; the four corners are small anti-aliased images (see
    aa_corner_tiles), so the curves are smooth. Items are created once; a resize only moves them (coords) and a
    theme change only re-colours them, so redrawing is cheap and never touches the card's text."""
    RADIUS = 10

    def __init__(self, parent, fill="card", border="border"):
        super().__init__(parent, bg=P["content"], highlightthickness=0)
        self._fill_role, self._border_role, self._size = fill, border, (0, 0)
        self._r = sc(self.RADIUS)
        c = self
        self._fills = [c.create_rectangle(0, 0, 1, 1, width=0), c.create_rectangle(0, 0, 1, 1, width=0)]
        self._corners = [c.create_image(0, 0, anchor="nw") for _ in range(4)]       # TL, TR, BL, BR
        self._lines = [c.create_line(0, 0, 1, 1) for _ in range(4)]                  # top, bottom, left, right
        self.bind("<Configure>", self._on_size)
        self._colour()

    def _colour(self):
        fill, border = str(P[self._fill_role]), str(P[self._border_role])
        for i in self._fills:
            self.itemconfigure(i, fill=fill, outline=fill)
        for i in self._lines:
            self.itemconfigure(i, fill=border)
        self._tiles = aa_corner_tiles(self, self._r, fill, border, str(P["content"]))
        for item, img in zip(self._corners, self._tiles):
            self.itemconfigure(item, image=img)

    def _on_size(self, e):
        if (e.width, e.height) != self._size:
            self._size = (e.width, e.height)
            self._layout()

    def _layout(self):
        w, h = self._size
        if w < 4 or h < 4:
            return
        r = min(self._r, w // 2, h // 2)
        co = self.coords
        co(self._fills[0], r, 0, w - r, h)
        co(self._fills[1], 0, r, w, h - r)
        for i, (x, y) in zip(self._corners, ((0, 0), (w - self._r, 0), (0, h - self._r), (w - self._r, h - self._r))):
            co(i, x, y)
        for i, pts in zip(self._lines, ((r, 0, w - r, 0), (r, h - 1, w - r, h - 1),
                                        (0, r, 0, h - r), (w - 1, r, w - 1, h - r))):
            co(i, *pts)

    def redraw(self):                                                         # after a theme change
        self.configure(bg=P["content"])
        self._colour()
        self._layout()


def rounded_frame(parent, inset=None):
    """A card cell with rounded corners -> (outer, inner). Grid / pack `outer`; put the card content in `inner`
    (card colour). The rounded background is a canvas placed behind `inner`, so text is never overlapped."""
    inset = sc(3) if inset is None else inset
    outer = tk.Frame(parent, bg=P["content"])
    RoundedBG(outer).place(x=0, y=0, relwidth=1, relheight=1)
    inner = tk.Frame(outer, bg=P["card"])
    inner.pack(fill="both", expand=True, padx=inset, pady=inset)
    return outer, inner


class Badge(tk.Canvas):
    """Rounded 'pill' with a short text, e.g. the #1 WINNER badge. Sized from the text in the current font.
    When the room next to it is too small (narrow window, long text) it shrinks to its `short` text ("#1")
    instead of being cut off; fit(room) is called by the container with the free width."""
    def __init__(self, parent, text, bg, fill="good", ink="badge_fg", size=8, short=None):
        super().__init__(parent, bg=bg, highlightthickness=0)
        self.text, self.short, self._compact = text, short, False
        self._fill_role, self._ink_role, self._size = fill, ink, size
        self.redraw()

    def _shown(self):
        return self.short if (self._compact and self.short) else self.text

    def _width(self, text):
        return measure_font(self, fsize(text, self._size), bold=True).measure(text) + sc(18)

    def fit(self, room):
        compact = bool(self.short) and room < self._width(self.text)
        if compact != self._compact:
            self._compact = compact
            self.redraw()

    def redraw(self):
        text = self._shown()
        f = measure_font(self, fsize(text, self._size), bold=True)
        w, h = f.measure(text) + sc(18), f.metrics("linespace") + sc(4)
        self.configure(width=w, height=h)
        self.delete("all")
        self._img = aa_image(self, w, h, min(h / 2, sc(8)), P[self._fill_role], self.cget("bg"))   # smooth pill
        self.create_image(0, 0, anchor="nw", image=self._img)
        self.create_text(w / 2, h / 2, text=text, fill=str(P[self._ink_role]),
                         font=ui_font(self._size, "bold", text=text))


class InfoPanel(tk.Frame):
    """Explanation card shown inside the main window (replaces a separate dialog window): the section title,
    "What is it?" and "Why is it useful?" in the program's theme, font and rounded corners. It closes with the
    Close button, the x, Esc, or a click anywhere outside it. Only one card exists at a time."""
    WIDTH = 520

    @classmethod
    def open(cls, root, topic):
        cls.close(root)
        root._info_panel = cls(root, topic)

    @staticmethod
    def close(root):
        panel = getattr(root, "_info_panel", None)
        root._info_panel = None
        if panel is not None and panel.winfo_exists():
            root.unbind("<Escape>", panel._esc_id)
            root.unbind("<Button-1>", panel._click_id)
            panel.destroy()

    def __init__(self, root, topic):
        width = min(sc(self.WIDTH), max(260, root.winfo_width() - sc(60)))
        super().__init__(root, bg=P["content"])
        outer, body = make_card(self, None, pad=(16, 12))
        outer.pack(fill="both", expand=True)
        A, J = a_start(), j_start()
        head = tk.Frame(body, bg=P["card"])
        head.pack(fill="x")
        close_x = tk.Label(head, text="\u2715", bg=P["card"], fg=P["muted"], font=ui_font(11, "bold"), cursor="hand2")
        close_x.pack(side=s_end())
        close_x.bind("<Button-1>", lambda e: self.close(root) or "break")
        self.title_text = T("info_" + topic + "_title")
        tk.Label(head, text=self.title_text, bg=P["card"], fg=P["text"], font=ui_font(12, "bold"), anchor=A
                 ).pack(side=s_start(), fill="x", expand=True)
        wrap_px = width - sc(70)
        chars = max(24, wrap_px // 7)
        parts = []
        for heading, key in (("info_what", "_what"), ("info_use", "_use")):
            tk.Label(body, text=T(heading), bg=P["card"], fg=P["accent"], font=ui_font(9, "bold"), anchor=A
                     ).pack(fill="x", pady=(10, 0))
            raw = tr("info_" + topic + key)
            text = wrapD(raw, chars)
            parts.append(text)
            tk.Label(body, text=text, bg=P["card"], fg=P["text"], font=ui_font(10), anchor=A, justify=J,
                     wraplength=0 if text != raw else wrap_px).pack(fill="x", pady=(2, 0))
        self.body_text = "\n\n".join(parts)
        ttk.Button(body, text=T("btn_close"), command=lambda: self.close(root)).pack(side=s_end(), pady=(12, 0))
        self.place(relx=.5, rely=.42, anchor="center", width=width)
        self.lift()
        self._born = time.perf_counter()
        self._esc_id = root.bind("<Escape>", lambda e: self.close(root), add="+")
        self._click_id = root.bind("<Button-1>", self._outside, add="+")

    def _outside(self, e):
        """A click outside the card closes it (the click that opened it is ignored)."""
        if time.perf_counter() - self._born < 0.3:
            return
        w = e.widget
        while w is not None and w is not self:
            w = getattr(w, "master", None)
        if w is None:
            self.close(self.master)


def info_button(parent, topic, bg=None):
    """Round (i) badge placed next to a section title; `bg` is the palette colour of the parent."""
    return InfoDot(parent, topic, bg if bg is not None else P["card"])


def make_card(parent, title=None, hint=None, info=None, gloss_text=None, pad=(12, 8)):
    """Card with rounded corners and a thin border. Returns (outer, body); put your widgets in `body` (pack)."""
    outer, inner = rounded_frame(parent)
    body = tk.Frame(inner, bg=P["card"])
    body.pack(fill="both", expand=True, padx=pad[0], pady=pad[1])
    if title:
        head = tk.Frame(body, bg=P["card"])
        head.pack(fill="x", pady=(0, 8))
        tk.Label(head, text=title, bg=P["card"], fg=P["text"], font=ui_font(11, "bold")
                 ).pack(side=s_start())
        if gloss_text:
            gloss_label(head, gloss_text, P["card"], P["muted"]).pack(side=s_start(), padx=(8, 0))
        if info:
            info_button(head, info).pack(side=s_start(), padx=8)
        if hint:
            tk.Label(head, text=hint, bg=P["card"], fg=P["muted"], font=ui_font(9)
                     ).pack(side=s_end())
    return outer, body


def auto_scroll(sb):
    """yscrollcommand for `sb` that hides the scrollbar while everything fits (no empty grey bar beside a table)."""
    def command(lo, hi):
        sb.set(lo, hi)
        fits = float(lo) <= 0.0 and float(hi) >= 1.0
        if fits and sb.winfo_manager():
            sb.pack_forget()
        elif not fits and not sb.winfo_manager():
            sb.pack(side="right", fill="y")
    return command


def make_tree(parent, columns, height, autohide=False):
    """Modern Treeview + vertical scrollbar inside one frame -> (frame, tree)."""
    frame = tk.Frame(parent, bg=P["card"])
    tree = ttk.Treeview(frame, columns=columns, show="headings", height=height, style="Modern.Treeview")
    sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=auto_scroll(sb) if autohide else sb.set)
    tree.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    tree.tag_configure("odd", background=P["zebra"])
    tree.tag_configure("best", background=P["best_row"])
    return frame, tree


class ScrollFrame(tk.Frame):
    """
    Vertical scroll container: when the window is shorter than the content (e.g. a 1366x768
    laptop) the page scrolls instead of squashing the tables; otherwise it just fills the window.
    (Mouse-wheel handling is done once by the application, see SupplierApp._on_wheel.)
    """
    def __init__(self, parent, bg, padding=(0, 0, 0, 0), width=None):
        super().__init__(parent, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, **({"width": width} if width else {}))
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        l, t, r, b = padding
        self._pad = (l, t, r, b)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self.win = self.canvas.create_window((l, t), window=self.inner, anchor="nw")
        bind_resize(self.canvas, lambda e: self._layout())
        self._sig = None
        self.inner.bind("<Configure>", self._inner_changed, add="+")
        self.inner.bind("<<ContentChanged>>", lambda e: self._layout(), add="+")
        self.canvas.configure(yscrollincrement=1)          # one scroll unit = one pixel -> smooth gliding
        self._pending, self._glide_job = 0.0, None         # pixels still to scroll / the scheduled glide step
        self._last_req = -1                                # content height the scroll region was computed for

    def scroll_pixels(self, px):
        """Queue a scroll of `px` pixels. Touchpads send dozens of tiny events per second and every canvas move
        repositions all the child windows of the page, so the moves are coalesced: one glide step per ~16 ms that
        covers a share of the distance still to go (smooth start/stop, no tearing, never more than 60 moves/s)."""
        self._pending += px
        if self._glide_job is None:
            self._glide_job = self.after(1, self._glide)

    def _glide(self):
        self._glide_job = None
        t0 = time.perf_counter()
        self.check()
        top, bottom = self.canvas.yview()
        limit_up, limit_down = top > 0.0, bottom < 1.0
        if (self._pending < 0 and not limit_up) or (self._pending > 0 and not limit_down):
            self._pending = 0.0                                  # already at the top / bottom
            return
        step = int(self._pending * 0.4)
        if step == 0 and abs(self._pending) >= 1:
            step = 1 if self._pending > 0 else -1
        if step:
            self._pending -= step
            self.canvas.yview_scroll(step, "units")
            self.canvas.update_idletasks()                      # finish painting this move before the next one
            spent = int((time.perf_counter() - t0) * 1000)      # slow machine: wait at least as long as a move costs
            self._glide_job = self.after(max(GLIDE_MS, spent), self._glide)
        else:
            self._pending = 0.0

    @property
    def gliding(self):
        return self._glide_job is not None

    def _inner_changed(self, e):
        """Re-layout when the content's size or REQUESTED height changed - not when it merely moved (scrolling)."""
        sig = (e.width, e.height, self.inner.winfo_reqheight())
        if sig != self._sig:
            self._sig = sig
            self._layout()

    def check(self):
        """Re-compute the scroll region when the content grew or shrank since the last layout (e.g. a chart that
        was resized after being painted). The page frame has a forced size, so Tk sends no event for this."""
        if self.inner.winfo_reqheight() != self._last_req:
            self._layout()

    def _layout(self):
        l, t, r, b = self._pad
        self._last_req = self.inner.winfo_reqheight()
        need, have = self._last_req + t + b, self.canvas.winfo_height()
        width = max(1, self.canvas.winfo_width() - l - r)
        height = max(need, have) - t - b
        self.canvas.itemconfigure(self.win, width=width, height=height)
        self.canvas.configure(scrollregion=(0, 0, self.canvas.winfo_width(), height + t + b))
        if need > have > 1:
            if not self.vsb.winfo_ismapped():
                self.vsb.pack(side="right", fill="y")
        elif self.vsb.winfo_ismapped():
            self.vsb.pack_forget()
            self.canvas.yview_moveto(0)


class CompareDialog(tk.Toplevel):
    """Head-to-head comparison window for two chosen suppliers (themed + translated)."""

    def __init__(self, parent, ranking, weights):
        super().__init__(parent)
        self.title(tr("cmp_title"))
        self.configure(bg=P["content"])
        self.transient(parent)
        self.ranking, self.weights = ranking, weights        # snapshot of the last calculation
        names = [r["name"] for r in ranking]
        shown_names = [D(n) for n in names]
        self.disp = dict(zip(shown_names, names))            # text shown in the lists -> real supplier name
        self.var_a, self.var_b = tk.StringVar(value=shown_names[0]), tk.StringVar(value=shown_names[1])
        self.prev = {"a": shown_names[0], "b": shown_names[1]}           # last valid choices
        A = a_start()

        pad = tk.Frame(self, bg=P["content"])
        pad.pack(fill="both", expand=True, padx=18, pady=16)
        tk.Label(pad, text=T("cmp_title"), bg=P["content"], fg=P["text"], anchor=A,
                 font=ui_font(14, "bold")).pack(fill="x")

        pick = tk.Frame(pad, bg=P["content"])
        pick.pack(anchor=A, pady=(10, 10))
        for lbl, var, side in ((T("cmp_sup1"), self.var_a, "a"), (T("cmp_sup2"), self.var_b, "b")):
            tk.Label(pick, text=lbl, bg=P["content"], fg=P["muted"], font=ui_font(9, "bold")
                     ).pack(side=s_start())
            cb = ttk.Combobox(pick, textvariable=var, values=shown_names, state="readonly", width=22,
                              style="Dlg.TCombobox")
            cb.pack(side=s_start(), padx=(6, 16))
            cb.bind("<<ComboboxSelected>>", lambda e, s=side: self._changed(s))
        ttk.Button(pick, text=T("btn_swap"), command=self.swap).pack(side=s_start())

        card, body = make_card(pad)                           # verdict card
        card.pack(fill="x")
        self.verdict, self.wins, self.edges = tk.StringVar(), tk.StringVar(), tk.StringVar()
        J = j_start()
        tk.Label(body, textvariable=self.verdict, bg=P["card"], fg=P["good"], anchor=A, justify=J,
                 font=ui_font(15, "bold")).pack(fill="x")
        tk.Label(body, textvariable=self.wins, bg=P["card"], fg=P["text"], anchor=A, justify=J,
                 font=ui_font(10)).pack(fill="x")
        tk.Label(body, textvariable=self.edges, bg=P["card"], fg=P["muted"], anchor=A, justify=J,
                 font=ui_font(9)).pack(fill="x")

        cols = ("crit", "raw_a", "raw_b", "sc_a", "sc_b", "wt", "w_a", "w_b", "better")
        card2, body2 = make_card(pad)
        card2.pack(fill="x", pady=(10, 0))
        frame, self.tree = make_tree(body2, cols, 5)
        frame.pack(fill="x")
        for c, t, w, anc in (("crit", T("col_criterion"), 170, "w"), ("raw_a", T("cmp_raw1"), 75, "center"),
                             ("raw_b", T("cmp_raw2"), 75, "center"), ("sc_a", T("cmp_sc1"), 90, "center"),
                             ("sc_b", T("cmp_sc2"), 90, "center"), ("wt", T("cmp_weight"), 70, "center"),
                             ("w_a", T("cmp_w1"), 90, "center"), ("w_b", T("cmp_w2"), 90, "center"),
                             ("better", T("cmp_better"), 190, "center")):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=anc)
        self.tree.tag_configure("a", background=P["cmp_a"])
        self.tree.tag_configure("b", background=P["cmp_b"])
        self.tree.tag_configure("total", background=P["best_row"], font=ui_font(10, "bold"))

        foot = tk.Frame(pad, bg=P["content"])
        foot.pack(fill="x", pady=(8, 0))
        self.lab_a = tk.Label(foot, bg=P["cmp_a"], fg=P["text"], font=ui_font(9), padx=8, pady=2)
        self.lab_b = tk.Label(foot, bg=P["cmp_b"], fg=P["text"], font=ui_font(9), padx=8, pady=2)
        self.lab_a.pack(side=s_start())
        self.lab_b.pack(side=s_start(), padx=8)
        tk.Label(foot, text=T("cmp_note"), bg=P["content"], fg=P["muted"], font=ui_font(9)
                 ).pack(side=s_start())
        ttk.Button(foot, text=T("btn_close"), command=self.destroy).pack(side=s_end())

        self._render()
        self.update_idletasks()                               # center over the main window
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - self.winfo_reqwidth()) // 2)
        y = parent.winfo_rooty() + 60
        self.geometry(f"+{x}+{y}")
        self.focus_set()

    def swap(self):
        a, b = self.var_a.get(), self.var_b.get()
        self.var_a.set(b)
        self.var_b.set(a)
        self.prev = {"a": b, "b": a}
        self._render()

    def _changed(self, side):
        """Both selectors must hold different suppliers; otherwise warn and restore."""
        if self.var_a.get() == self.var_b.get():
            mbox.showwarning(tr("mb_cmp_title"), tr("mb_cmp_same"), parent=self)
            (self.var_a if side == "a" else self.var_b).set(self.prev[side])
            return
        self.prev = {"a": self.var_a.get(), "b": self.var_b.get()}
        self._render()

    def _render(self):
        a = self.disp.get(self.var_a.get(), self.var_a.get())
        b = self.disp.get(self.var_b.get(), self.var_b.get())
        c = compare_suppliers(self.ranking, a, b, self.weights)
        if c["diff"] > TIE_EPS:
            self.verdict.set(T("cmp_leads", a=a, d=fnum(c['diff'], 2),
                                ta=fnum(c['total_a'], 2), tb=fnum(c['total_b'], 2)))
        elif c["diff"] < -TIE_EPS:
            self.verdict.set(T("cmp_leads", a=b, d=fnum(-c['diff'], 2),
                                ta=fnum(c['total_b'], 2), tb=fnum(c['total_a'], 2)))
        else:
            self.verdict.set(T("cmp_tie", t=fnum(c['total_a'], 2)))
        tie_txt = tr("cmp_tie_part", n=c["ties"]) if c["ties"] else ""
        self.wins.set(T("cmp_wins", a=a, na=c["wins_a"], b=b, nb=c["wins_b"], tie=tie_txt))
        lines = []
        for name, edge, sign in ((a, c["edge_a"], 1), (b, c["edge_b"], -1)):
            if edge:
                lines.append(T("cmp_edge", n=name, c=edge["label"],
                                g=fnum(sign * (edge['w_a'] - edge['w_b']), 2)))
        self.edges.set("\n".join(lines) if lines else T("cmp_equal"))
        self.lab_a.config(text=T("cmp_leg_a", n=a))
        self.lab_b.config(text=T("cmp_leg_b", n=b))

        self.tree.delete(*self.tree.get_children())
        for r in c["rows"]:
            arrow = "↓" if r["direction"] == "cost" else "↑"
            who = D(a if r["better"] == "a" else b if r["better"] == "b" else tr("cmp_tie_word"))
            self.tree.insert("", "end", tags=(r["better"],) if r["better"] else (), values=(
                D(f"{r['label']} {arrow}"), fmt_num(r["raw_a"]), fmt_num(r["raw_b"]),
                fnum(r['score_a'], 1), fnum(r['score_b'], 1), f"{r['weight']:.0%}",
                fnum(r['w_a'], 2), fnum(r['w_b'], 2), who))
        final = D(a if c["diff"] > TIE_EPS else b if c["diff"] < -TIE_EPS else tr("cmp_tie_word"))
        self.tree.insert("", "end", tags=("total",), values=(
            T("cmp_final"), "", "", "", "", "100%", fnum(c['total_a'], 2), fnum(c['total_b'], 2), final))


# =====================================================================
# 7) Main window
#    Layout (top to bottom): header + tab bar + control card (data, weights, Calculate) + results pages + footer.
#    A language change rebuilds the window and keeps all data; theme and font changes only re-colour / re-font in place.
# =====================================================================
class SupplierApp(tk.Tk):
    def __init__(self, theme="light", lang="en", font="system", persist=False):
        super().__init__()
        _APP["main"] = self
        self.persist = persist           # True only from main(): remember theme/language/font between runs
        pick_font(self, font)
        self.font_choice = FONT_CHOICE
        detect_display_fix(self)
        try:
            self._icon = tk.PhotoImage(master=self, data=LOGO_PNG_B64)
            self.iconphoto(True, self._icon)                    # taskbar / title-bar icon
        except tk.TclError:
            pass
        self.theme = theme if theme in THEMES else "light"
        set_theme(self.theme)
        set_language(lang)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{min(1440, sw - 40)}x{min(900, sh - 80)}+20+10")   # fits small laptop screens
        self.minsize(1040, 600)
        self.suppliers = []          # source of truth: validated supplier dicts (a TrackedList, see property)
        self.ranking = []            # last computed ranking
        self.last_weights = {}       # weights used in the last calculation
        self._last_view = None       # (ranking, stats, equal) of the last valid calculation
        self.scenario_id = DEFAULT_SCENARIO
        self._results_state = "none"  # "none" (never calculated) | "ready" | "stale" (inputs changed)
        self._calc_w = None           # weights at the last calculation
        self._calc_fp = None          # fingerprint of the suppliers at the last calculation
        self._calc_ver = None         # suppliers.version at the last calculation (fast "unchanged" check)
        self._eval_cache = EvalCache()  # last evaluation, found again by (suppliers fingerprint, weights)
        self._calc_origin, self._calc_ms = None, 0   # how the current results were obtained: "new" | "cache"
        self._tab = "overview"        # selected tab: overview | charts | recs (only "overview" before Calculate)
        self._recs_memo, self._recs_shown = None, None   # recommendations of the last view (computed on demand)
        self._view_state = None       # state the dashboard is currently showing (avoids redundant re-layout)
        self._import_name, self._import_ver = "", None   # file the suppliers came from (until they are edited)
        self._scn_ver = None                              # suppliers.version right after a scenario was loaded
        self._job = None              # running background import (BackgroundJob) or None
        self._fills = {}              # Treeview -> [token, next row, total rows, row source] of a table being filled
        self._import_path, self._import_dlg, self._import_lbl = "", None, None
        self._edit_index = None      # row being edited (None = normal add mode)
        self._details_open = False   # statistics/formulas section starts collapsed
        self._weights_text = {}      # weight entries text (kept when the window is rebuilt)
        self._entry_text = [""] * 5  # "add supplier" entries text
        self.w_vars, self.entry_vars = {}, []
        self.status_var = tk.StringVar(value=T("status_ready"))
        self._scroll_idle = None
        self.bind_all("<<ChartPainted>>", lambda e: self._relayout())
        for key in ("Prior", "Next", "Up", "Down", "Home", "End"):
            self.bind_all("<" + key + ">", self._on_scroll_key)
        self.bind_all("<MouseWheel>", self._on_wheel)               # Windows / macOS wheel
        self.bind_all("<Button-4>", self._on_wheel)                 # Linux wheel up
        self.bind_all("<Button-5>", self._on_wheel)                 # Linux wheel down
        self._bind_shortcuts()
        self._update_scale()
        self._build_ui()             # starts empty: no suppliers, default weights, no results

    # Shortcuts avoid the keys Tk's entry boxes already use (Ctrl+A/E/D/K/T/B/F/H and the clipboard keys), so
    # typing and editing in the entries is never affected.
    SHORTCUTS = (("<Control-Key-1>", "tab_overview"), ("<Control-Key-2>", "tab_charts"), ("<Control-Key-3>", "tab_recs"),
                 ("<F5>", "calculate"), ("<Control-Return>", "calculate"), ("<Control-o>", "load_csv"),
                 ("<Control-s>", "export_csv"), ("<Control-S>", "export_excel"), ("<Control-p>", "export_pdf"),
                 ("<Control-m>", "open_compare"), ("<Control-R>", "reset_defaults"), ("<F1>", "show_shortcuts"))

    def _bind_shortcuts(self):
        for seq, name in self.SHORTCUTS:
            self.bind_all(seq, lambda e, n=name: self._run_shortcut(n))

    def _run_shortcut(self, name):
        if self._job is None or name in ("show_shortcuts",):        # while a file is being read only F1 works
            getattr(self, name)()
        return "break"

    def tab_overview(self):
        self._show_tab("overview")

    def tab_charts(self):
        self._show_tab("charts")

    def tab_recs(self):
        self._show_tab("recs")

    def show_shortcuts(self):
        mbox.showinfo(tr("mb_shortcuts_title"), tr("mb_shortcuts"))

    def _update_scale(self):
        """Pixel sizes of the drawn shapes follow the screen density (Tk's scaling: 1.333 at 96 dpi)."""
        global UI_SCALE
        UI_SCALE = min(3.0, max(1.0, round(float(self.tk.call("tk", "scaling")) / (96 / 72) * 4) / 4))

    # ---------- (re)build ----------
    def _build_ui(self):
        """Build every widget using the CURRENT theme palette and language."""
        self._view_state = None                                # every widget is new: nothing is shown yet
        self.title(BRAND + " - " + tr("app_title"))           # product name stays Latin; the description follows the language
        self.configure(bg=P["content"])
        self._setup_style()
        self.columnconfigure(0, weight=1)
        self.columnconfigure(1, weight=0)
        self.rowconfigure(0, weight=0)
        self.rowconfigure(1, weight=0)
        self.rowconfigure(2, weight=1)
        self.rowconfigure(3, weight=0)
        self._build_topbar()
        self._build_main(0)
        self._build_footer()
        self.scenario_var.set(scn_label(self.scenario_id))
        self._update_scn_gloss()
        self._apply_results_state()
        self._update_load_line()

    @property
    def suppliers(self):
        return self._suppliers

    @suppliers.setter
    def suppliers(self, rows):                       # every list is tracked: edits bump its version number
        self._suppliers = rows if isinstance(rows, TrackedList) else TrackedList(rows)

    # ---------- results state (empty -> ready -> stale) ----------
    def _weights_sig(self):
        """The four weights as numbers (raw text when not a number) - tiny, compared on every keystroke."""
        ws = []
        for k in KEYS:
            t = self.w_vars[k].get().strip().replace(",", ".") if k in self.w_vars else ""
            try:
                ws.append(float(t))
            except ValueError:
                ws.append(t)
        return tuple(ws) + directions_sig()                  # a Cost / Benefit switch also makes results stale

    def _sup_unchanged(self):
        """Are the suppliers the same as at the last calculation? O(1) while the list's version is the same;
        after an edit the (short) fingerprint is compared, so changing a value back counts as unchanged."""
        if self.suppliers.version == self._calc_ver:
            return True
        if fingerprint(self.suppliers) == self._calc_fp:
            self._calc_ver = self.suppliers.version
            return True
        return False

    def _sync_state(self):
        """If inputs changed after a calculation, drop the old results (state 'stale').
        The 4 weights are compared first; the supplier data only when the weights are unchanged."""
        if self._results_state == "ready" and (self._calc_w != self._weights_sig()
                                               or not self._sup_unchanged()):
            self._results_state = "stale"
            self._last_view = None
            self.ranking = []
            self._clear_results_widgets()
        self._apply_results_state()
        self._update_load_line()

    def _clear_results_widgets(self):
        """Old results must not linger (even hidden) once the inputs changed: empty the ranking / statistics
        tables and the bar chart. Cheap; done once at the moment the results become stale."""
        if not hasattr(self, "res_tree"):
            return
        self._fill_tree(self.res_tree, 0, lambda i: None)       # also cancels a table fill still in progress
        self.stat_tree.delete(*self.stat_tree.get_children())
        self.bars.delete("all")
        self._clear_pages()

    def _reset_results(self):
        self._results_state, self._calc_w, self._calc_fp, self._calc_ver = "none", None, None, None
        self._calc_origin = None
        self._recs_memo = None
        self._last_view, self.ranking, self.last_weights = None, [], {}
        self._clear_results_widgets()
        self._apply_results_state()

    def _require_results(self):
        if self._results_state == "ready":
            return True
        alert("showinfo", "mb_calc_first_title", "mb_calc_first_text")
        return False

    def _update_checklist(self):
        try:
            total = sum(float(v.get().replace(",", ".")) for v in self.w_vars.values())
            wtxt, wok = fnum(total, 4), abs(total - 1.0) <= WEIGHT_TOL
        except ValueError:
            wtxt, wok = "-", False
        n = len(self.suppliers)
        lines = [f"{'✔' if n >= 2 else '○'}  " + tr("chk_suppliers", n=n),
                 f"{'✔' if wok else '○'}  " + tr("chk_weights", v=wtxt),
                 "○  " + tr("chk_calc")]
        self.empty_steps.config(text=D("\n".join(lines)))

    def _apply_results_state(self):
        """Show the dashboard only when the results are up to date; otherwise a guidance card."""
        if not hasattr(self, "empty_card") or not self.empty_card.winfo_exists():
            return
        self._update_cache_label()
        self._update_tabs()
        if self._results_state != "ready" and self._results_state == self._view_state:
            return self._update_checklist()           # same guidance card: only the checklist can change
        self._view_state = self._results_state
        parts = (self.kpis, self.info_box, self.rank_card, self.details_card)
        if self._results_state == "ready":
            self.empty_card.grid_remove()
            for w in parts:
                w.grid()
            return self._relayout()
        for w in parts:
            w.grid_remove()
        key = "stale" if self._results_state == "stale" else "empty"
        self.empty_title.config(text=T(key + "_title"))
        self.empty_title_gloss.config(text=Gd(key + "_title"))
        self.empty_msg.config(text=T(key + "_text"))
        self.empty_gloss.config(text=Gd(key + "_text"), font=ui_font(9, text=Gd(key + "_text")))
        self._update_checklist()
        self.empty_card.grid()
        self._relayout()

    def _cache_text(self):
        """One quiet line: state of the results + what the result cache holds."""
        st, cache = self._results_state, self._eval_cache
        if st == "stale":
            return tr("cache_stale")
        tail = tr("cache_full", h=cache.hits) if cache.key is not None else tr("cache_empty")
        if st == "ready":
            how = [tr("cache_hit")] if self._calc_origin == "cache" else []      # "calculated in x ms" is in the status bar
            return " \u00b7 ".join([tr("cache_up"), *how, tail])
        return f"{tr('cache_none')} \u00b7 {tail}"

    def _update_cache_label(self):
        lbl = getattr(self, "cache_lbl", None)
        if lbl is None or not lbl.winfo_exists():
            return
        text = D(self._cache_text())
        if lbl.cget("text") != text:
            lbl.config(text=text)
        stale = self._results_state == "stale"
        want = P["warn"] if stale else P["muted"]
        if str(lbl.cget("fg")) != str(want):
            lbl.config(fg=want)

    def _fit_notes(self, width):
        """The quiet note lines may use the width of the block they sit under."""
        w_scn, w_dat = max(160, int(width * .36)), max(120, int(width * .24))
        if int(self.scn_gloss.cget("wraplength")) != w_scn:
            self.scn_gloss.config(wraplength=w_scn)
        for lbl, w in ((self.load_lbl, int(width * .34)), (self.dq_lbl, w_dat)):
            if int(lbl.cget("wraplength")) != w:
                lbl.config(wraplength=w)

    def _data_source(self):
        """Where the suppliers on screen came from: ("none"|"file"|"scenario"|"manual", name)."""
        if not len(self.suppliers):
            return "none", ""
        ver = self.suppliers.version
        if self._import_name and self._import_ver == ver:
            return "file", self._import_name
        if self._scn_ver is not None and self._scn_ver == ver:
            return "scenario", scenario_name(self.scenario_id)
        return "manual", ""

    def _source_text(self):
        kind, name = self._data_source()
        n, c = len(self.suppliers), len(KEYS)
        return {"file": lambda: tr("src_file", f=name, n=n, c=c), "scenario": lambda: tr("src_scenario", s=name, n=n, c=c),
                "manual": lambda: tr("src_manual", n=n, c=c)}.get(kind, lambda: "")()

    def _update_dq(self):
        """Short data-quality line: always after a file import, otherwise only when something looks wrong."""
        lbl = getattr(self, "dq_lbl", None)
        if lbl is None or not lbl.winfo_exists():
            return
        kind = self._data_source()[0]
        key = (self.suppliers.version, kind, LANG, len(self.suppliers))
        if key == self._dq_key:
            return
        self._dq_key = key
        notes = data_quality_notes(self.suppliers) if kind != "none" else []
        if notes:
            shown = [tr(code, **args) for code, args in notes[:2]]
            if len(notes) > 2:
                shown.append(tr("dq_more", k=len(notes) - 2))
            lbl.config(text=D(tr("dq_head") + " " + " \u00b7 ".join(shown)), fg=P["warn"])
        elif kind == "file":
            lbl.config(text=D(tr("dq_ok")), fg=P["good"])
        else:
            return lbl.grid_remove()
        lbl.grid()

    def _update_load_line(self):
        """Short summary under the import button: how many suppliers / criteria are loaded (no results shown)."""
        lbl = getattr(self, "load_lbl", None)
        if lbl is None or not lbl.winfo_exists():
            return
        n = len(self.suppliers)
        kind, name = self._data_source()
        key = (n, kind, name, self.scenario_id if kind == "scenario" else None)
        if key == self._load_key and lbl.winfo_ismapped() == bool(n):
            return                                                  # nothing to redraw (called on every keystroke)
        self._load_key = key
        text = self._source_text()
        if text:
            lbl.config(text=D(text))
        sub = getattr(self, "dash_sub", None)
        if sub is not None and sub.winfo_exists():                  # the results header names the data it shows
            sub.config(text=T("dash_sub"))                           # the data source is shown in the control card
        self._update_scn_gloss()
        self._update_dq()
        if bool(text) != self._load_shown:
            self._load_shown = bool(text)
            if text:
                lbl.grid()
            else:
                lbl.grid_remove()

    def _relayout(self):
        """The content height changed (results shown / hidden, details opened): a page whose content is now
        taller than the window must become scrollable instead of squeezing its tables."""
        self.after_idle(self._relayout_now)

    def _relayout_now(self):
        try:
            self.update_idletasks()                           # let nested frames finish their own size changes first
        except tk.TclError:
            return
        for name in ("_main_scroll",):
            sf = getattr(self, name, None)
            try:
                if sf is not None and sf.winfo_exists():     # a language change may have rebuilt the page meanwhile
                    sf._layout()
            except tk.TclError:
                pass

    def _show_why(self, ex):
        """Fill the 'why is #1 ahead' card: 2-3 sentences + one chip per criterion (points vs 2nd place)."""
        lines = why_lines(ex)
        self.why_head.set(D(lines[0]))
        self.why_sub.set(D("\n".join(lines[1:])))
        for w in self.why_chips.winfo_children():
            w.destroy()
        self.why_chips.columnconfigure((0, 1), weight=1, uniform="chip")
        for i, d in enumerate(ex["deltas"]):
            color = P["chip_pos"] if d["delta"] > TIE_EPS else P["chip_neg"] if d["delta"] < -TIE_EPS else P["btn_bg"]
            tk.Label(self.why_chips, text=D(f"{crit_short(d['key'])}  {d['delta']:+.2f}"), bg=color, fg=P["text"],
                     font=ui_font(8, "bold"), padx=6, pady=2).grid(row=i // 2, column=mirror(i % 2, 2),
                                                                      sticky="ew", padx=2, pady=1)

    def _render_note(self):
        """Fill the 'equal criteria' note (wrapped by us when Arabic has to be shaped manually)."""
        if not self._note_src:
            return
        width = self.note_frame.winfo_width()
        chars = max(24, (width - 40) // 7) if width > 1 else 100
        text = wrapD(self._note_src, chars)
        if self.note_var.get() != text:
            self.note_var.set(text)

    def _update_scn_gloss(self):
        """Small line under the scenario list: the selected scenario's name in the other language."""
        kind = self._data_source()[0]
        mark = T("scn_from_file")
        if kind == "file":                                        # the list must not suggest a scenario is in use
            if self.scenario_var.get() != mark:
                self.scenario_var.set(mark)
        elif self.scenario_var.get() in (STRINGS["en"]["scn_from_file"], STRINGS["ar"]["scn_from_file"]):
            self.scenario_var.set(scn_label(self.scenario_id))
        self.scn_gloss.config(text="")

    def apply_settings(self, theme=None, lang=None, font=None):
        """
        Change theme, language and/or font without restarting; suppliers, weights, edits and results stay.
        * theme / font -> applied IN PLACE: every widget is re-coloured / re-fonted from the roles it was built
          with (see _restyle) and only the top bar is rebuilt (its selected buttons change). Nothing else is
          destroyed, so tables keep their rows, selection and scroll position.
        * language     -> the whole layout is mirrored (RTL) and every text changes, so the UI is rebuilt once.
        """
        theme_changed = theme in THEMES and theme != self.theme
        lang_changed = lang in STRINGS and lang != LANG
        font_changed = font is not None and font != self.font_choice
        if not (theme_changed or lang_changed or font_changed):
            return
        InfoPanel.close(self)                                  # an open explanation card would keep the old colours / texts
        if theme_changed:
            self.theme = theme
            set_theme(theme)
        if lang_changed:
            set_language(lang)
        if font_changed:
            pick_font(self, font)
            self.font_choice = FONT_CHOICE
        if self.persist:
            save_settings(self.theme, LANG, self.font_choice)
        for w in self.winfo_children():                   # the comparison window shows old colours / texts
            if isinstance(w, tk.Toplevel):
                w.destroy()
        if lang_changed:
            self._weights_text = {k: v.get() for k, v in self.w_vars.items()}
            self._entry_text = [v.get() for v in self.entry_vars]
            for child in self.winfo_children():
                child.destroy()
            self._build_ui()
            self._refresh_suppliers()
            if self._last_view:
                self._show_results(*self._last_view)
            self._apply_results_state()
        else:
            self._restyle()
        self.status_var.set(T("status_settings"))

    # ---------- in-place restyle (theme / font) ----------
    def _walk(self, w=None):
        w = w or self
        yield w
        for c in w.winfo_children():
            yield from self._walk(c)

    def _restyle(self):
        """Re-apply palette colours and the UI font to the existing widgets (no widget is destroyed
        except the small top bar, which is rebuilt because its selected buttons change)."""
        self._setup_style()                                    # ttk styles: buttons, tables, scrollbars
        for w in self._walk():
            if isinstance(w, ttk.Treeview):                    # row tags are not widget options
                w.tag_configure("odd", background=P["zebra"])
                w.tag_configure("best", background=P["best_row"])
            elif isinstance(w, ttk.Combobox):
                self._refresh_popdown(w)
            roles = w.__dict__.get("_roles")
            if not roles:
                continue
            try:
                keys = set(w.keys())
            except tk.TclError:
                continue
            upd = {}
            for opt, role in roles.items():
                if opt not in keys:
                    continue                                   # e.g. canvas item options
                upd[opt] = (FONT,) + tuple(role) if opt == "font" else P[role]
            if upd:
                try:
                    w.configure(**upd)
                except tk.TclError:
                    pass
        self.configure(bg=P["content"])
        for w in self._walk():
            if isinstance(w, (InfoDot, ThinBar, Logo, RoundedBG, Badge, SegControl, ChartCanvas)):          # their pictures are drawn, not widget options
                w.redraw()
        self._fit_result_columns()
        if self._results_state == "ready" and self.ranking:
            self._draw_bars()                                  # canvas text/rects are drawn, not widgets
        self._draw_weight_bar()
        self._topbar.destroy()
        self._build_topbar()
        self.update_idletasks()

    def _refresh_popdown(self, combo):
        """The drop-down list of a combobox is a separate Tk window: give it the new colours and font."""
        try:
            lb = str(self.tk.call("ttk::combobox::PopdownWindow", str(combo))) + ".f.l"
            self.tk.call(lb, "configure", "-background", P["input_bg"], "-foreground", P["text"],
                         "-selectbackground", P["accent"], "-selectforeground", "#ffffff", "-font", ui_font(10))
        except tk.TclError:
            pass

    def _font_selected(self, _event=None):
        label = self.font_var.get()
        value = self._font_values.get(label, "system")
        if value != self.font_choice:
            self.after(10, lambda: self.apply_settings(font=value))

    def _setting_clicked(self, theme=None, lang=None):
        """Called by the segmented buttons (after the click finished)."""
        if (theme and theme == self.theme) or (lang and lang == LANG):
            return
        self.after(10, lambda: self.apply_settings(theme=theme, lang=lang))

    # ---------- style ----------
    def _setup_style(self):
        st = ttk.Style(self)
        try:
            st.theme_use("clam")        # consistent look on Windows / macOS / Linux
        except tk.TclError:
            pass
        st.configure(".", font=ui_font(10), background=P["content"], foreground=P["text"])

        def button(name, bg, fg, hover, border=None, **extra):
            border = border or bg
            st.configure(name, background=bg, foreground=fg, bordercolor=border, lightcolor=bg,
                         darkcolor=bg, focuscolor=bg, relief="flat", borderwidth=1, **extra)
            st.map(name, background=[("active", hover)], foreground=[("active", fg)])

        button("TButton", P["btn_bg"], P["text"], P["btn_active"], P["input_border"], padding=(10, 6))
        button("Accent.TButton", P["accent"], P["on_accent"], P["accent_dark"], padding=(10, 6),
               font=ui_font(10, "bold"))
        button("Outline.TButton", P["outline_bg"], P["link"], P["outline_active"], P["link"],
               padding=(10, 6), font=ui_font(10, "bold"))
        self._round_ttk(st)
        st.configure("TEntry", padding=4, fieldbackground=P["input_bg"], foreground=P["text"],
                     insertcolor=P["text"], bordercolor=P["input_border"],
                     lightcolor=P["input_border"], darkcolor=P["input_border"])
        st.configure("TCombobox", padding=4, fieldbackground=P["input_bg"], foreground=P["text"],
                     background=P["input_bg"], arrowcolor=P["muted"], bordercolor=P["input_bg"],
                     lightcolor=P["input_bg"], darkcolor=P["input_bg"], arrowsize=13)
        st.map("TCombobox", fieldbackground=[("readonly", P["input_bg"])],
               foreground=[("readonly", P["text"])], selectbackground=[("readonly", P["input_bg"])],
               selectforeground=[("readonly", P["text"])], background=[("active", P["input_bg"])],
               arrowcolor=[("active", P["accent"])])
        self.option_add("*TCombobox*Listbox.background", P["input_bg"])
        self.option_add("*TCombobox*Listbox.foreground", P["text"])
        self.option_add("*TCombobox*Listbox.selectBackground", P["accent"])
        self.option_add("*TCombobox*Listbox.selectForeground", P["on_accent"])
        self.option_add("*TCombobox*Listbox.font", ui_font(10))
        st.configure("Modern.Treeview", rowheight=sc(23), font=ui_font(9), background=P["card"],
                     fieldbackground=P["card"], foreground=P["text"], borderwidth=0,
                     bordercolor=P["card"], lightcolor=P["card"], darkcolor=P["card"])
        st.map("Modern.Treeview", background=[("selected", P["sel"])], foreground=[("selected", P["text"])])
        st.configure("Modern.Treeview.Heading", font=ui_font(8, "bold"), background=P["head_bg"],
                     foreground=P["head_fg"], relief="flat", padding=(4, 6))
        st.map("Modern.Treeview.Heading", background=[("active", P["btn_active"])])
        st.configure("Vertical.TScrollbar", background=P["scroll"], troughcolor=P["scroll_trough"],
                     bordercolor=P["scroll_trough"], arrowcolor=P["text"], borderwidth=0, arrowsize=12)

    def _round_ttk(self, st):
        """Buttons, entries and drop-downs get the same smooth rounded corners as the cards: each ttk element is a
        9-slice picture (anti-aliased, cached) of a rounded box. Radius family: cards 10 / controls 7 / pills."""
        n = self._rs_n = getattr(self, "_rs_n", 0) + 1
        r = sc(7)
        # ttk TILES the middle slices of an image element: a wide, tall middle means a handful of tiles per widget
        # (a 2 px middle would be repainted hundreds of times on every resize)
        bw, bh = 2 * r + sc(64), 2 * r + sc(24)

        def pic(fill, border, bg):
            return aa_image(self, bw, bh, r, fill, bg, border)

        def element(tag, normal, *states, pad=2):
            name = f"rb{n}_{tag}"
            st.element_create(name, "image", pic(*normal), *[(s, pic(*v)) for s, v in states],
                              border=r, padding=pad, sticky="nswe", width=1, height=1)
            return name

        card, content, topbar = P["card"], P["content"], P["topbar"]
        buttons = {
            "TButton": ((P["btn_bg"], P["input_border"], card), [("pressed", (P["btn_active"], P["input_border"], card)),
                                                                 ("active", (P["btn_active"], P["input_border"], card))]),
            "Ghost.TButton": ((card, P["input_border"], card), [("pressed", (P["btn_active"], P["input_border"], card)),
                                                                ("active", (P["btn_bg"], P["input_border"], card))]),
            "GhostDanger.TButton": ((card, P["danger"], card), [("pressed", (P["btn_active"], P["danger"], card)),
                                                                ("active", (P["btn_bg"], P["danger"], card))]),
            "Accent.TButton": ((P["accent"], P["accent"], card), [("pressed", (P["accent_dark"], P["accent_dark"], card)),
                                                                  ("active", (P["accent_dark"], P["accent_dark"], card))]),
            "Outline.TButton": ((P["outline_bg"], P["link"], content), [("pressed", (P["outline_active"], P["link"], content)),
                                                                        ("active", (P["outline_active"], P["link"], content))]),
        }
        for style, (normal, states) in buttons.items():
            el = element("b" + style, normal, *states)
            st.layout(style, [(el, {"sticky": "nswe", "children": [
                ("Button.padding", {"sticky": "nswe", "children": [("Button.label", {"sticky": "nswe"})]})]})])
        st.configure("Ghost.TButton", background=card, foreground=P["text"], padding=(10, 6), anchor="center",
                     font=ui_font(10))
        st.map("Ghost.TButton", background=[("active", P["btn_bg"])], foreground=[("active", P["text"])])
        st.configure("GhostDanger.TButton", background=card, foreground=P["danger"], padding=(10, 6), anchor="center",
                     font=ui_font(10))
        st.map("GhostDanger.TButton", background=[("active", P["btn_bg"])], foreground=[("active", P["danger_dark"])])
        st.configure("TButton", anchor="center")
        st.configure("Accent.TButton", anchor="center")
        st.configure("Outline.TButton", anchor="center")
        for style, bg in (("TEntry", card), ("TCombobox", card), ("Top.TCombobox", topbar), ("Dlg.TCombobox", content)):
            field = element("f" + style, (P["input_bg"], P["input_border"], bg), ("focus", (P["input_bg"], P["accent"], bg)),
                            pad=(4, 2, 4, 2))
            if style == "TEntry":
                st.layout(style, [(field, {"sticky": "nswe", "children": [
                    ("Entry.padding", {"sticky": "nswe", "children": [("Entry.textarea", {"sticky": "nswe"})]})]})])
            else:
                st.layout(style, [(field, {"sticky": "nswe", "children": [
                    ("Combobox.downarrow", {"side": "right", "sticky": "ns"}),
                    ("Combobox.padding", {"sticky": "nswe", "children": [("Combobox.textarea", {"sticky": "nswe"})]})]})])

    def _set_status(self, msg):
        self.status_var.set(msg)

    @staticmethod
    def _scrolls_itself(w):
        """True when the widget under the pointer has its own scrollable content (a long table / list / text)."""
        if getattr(w, "_own_scroll", False) or w.winfo_class() in ("Treeview", "Listbox", "Text"):
            try:
                return tuple(w.yview()) != (0.0, 1.0)       # a table that shows all its rows must not swallow the wheel
            except tk.TclError:
                return False
        return False

    def _on_wheel(self, e):
        """Wheel / two-finger touchpad scrolls the page under the pointer, in pixels and in proportion to the
        gesture (many small deltas = a smooth glide; one wheel notch = a fixed step). Scrollable tables scroll themselves."""
        try:
            w = self.winfo_containing(e.x_root, e.y_root)
        except (KeyError, tk.TclError):
            return
        if w is None:
            return
        delta = getattr(e, "delta", 0)
        px = (-delta * (4 if sys.platform == "darwin" else 0.5)) if delta else (-WHEEL_STEP_PX if e.num == 4 else WHEEL_STEP_PX)
        if self._scrolls_itself(w):
            if getattr(w, "_own_scroll", False):                 # a small canvas with its own scroll bar
                w._carry = getattr(w, "_carry", 0.0) + px
                step = int(w._carry); w._carry -= step
                if step:
                    w.yview_scroll(step, "units")
            return
        x = w
        while x is not None and not isinstance(x, ScrollFrame):
            x = getattr(x, "master", None)
        if x is None or not x.vsb.winfo_ismapped():
            return
        self._scroll_begin()
        x.scroll_pixels(px)                                         # Windows: 120 per notch -> 60 px; macOS: small deltas
        return "break"

    def _charts_active(self):
        return self._tab == "charts"

    def _on_scroll_key(self, e):
        """PgUp / PgDn / Home / End / arrow keys scroll the page (unless the focus is in a text box or a list)."""
        w = self.focus_get()
        if w is not None and (w.winfo_toplevel() is not self or w.winfo_class() in ("Entry", "TEntry", "TCombobox", "Text", "Treeview", "Listbox", "TSpinbox")):
            return
        sf = getattr(self, "_main_scroll", None)
        if sf is None or not sf.vsb.winfo_ismapped():
            return
        page = sf.canvas.winfo_height() * 0.85
        px = {"Prior": -page, "Next": page, "Up": -WHEEL_STEP_PX, "Down": WHEEL_STEP_PX,
              "Home": -10 ** 6, "End": 10 ** 6}[e.keysym]
        self._scroll_begin()
        sf.scroll_pixels(px)
        return "break"

    def _scroll_begin(self):
        """A scroll gesture is running: chart repaints wait until 150 ms after its last event."""
        SCROLLING["busy"] = True
        if self._scroll_idle is not None:
            self.after_cancel(self._scroll_idle)
        self._scroll_idle = self.after(150, self._scroll_stopped)

    def _scroll_stopped(self):
        self._scroll_idle = None
        sf = getattr(self, "_main_scroll", None)
        if sf is not None and sf.winfo_exists() and sf.gliding:
            self._scroll_idle = self.after(60, self._scroll_stopped)     # the glide is still running
            return
        SCROLLING["busy"] = False

    # ---------- settings bar (top) ----------
    def _segmented(self, parent, options, current, command):
        """Two-or-more option switch with smooth rounded segments; the selected one is highlighted."""
        return SegControl(parent, options, current, command, P["topbar"])

    def _build_topbar(self):
        bar = tk.Frame(self, bg=P["topbar"], highlightbackground=P["border"], highlightthickness=1)
        self._topbar = bar
        bar.grid(row=0, column=0, columnspan=2, sticky="ew")
        inner = tk.Frame(bar, bg=P["topbar"])
        inner.pack(fill="x", padx=20, pady=4)
        brand = tk.Frame(inner, bg=P["topbar"])                    # logo (left) + name + signature line
        brand.pack(side=s_start())
        Logo(brand, P["topbar"]).pack(side="left")
        names = tk.Frame(brand, bg=P["topbar"])
        names.pack(side="left", padx=(10, 0))
        tk.Label(names, text=BRAND, bg=P["topbar"], fg=P["text"], font=ui_font(17, "bold"), anchor="w"
                 ).pack(anchor="w")
        tk.Label(names, text="Developed by Emad Aljuaid", bg=P["topbar"], fg=P["muted"], font=ui_font(8),
                 anchor="w").pack(anchor="w")
        lang_group = tk.Frame(inner, bg=P["topbar"])
        lang_group.pack(side=s_end(), padx=(18, 0))
        tk.Label(lang_group, text=T("lang_label"), bg=P["topbar"], fg=P["muted"],
                 font=ui_font(9, "bold")).pack(side=s_start(), padx=(8, 8))
        self._segmented(lang_group, [("en", "English"), ("ar", D("العربية"))], LANG,
                        lambda v: self._setting_clicked(lang=v)).pack(side=s_start())
        font_group = tk.Frame(inner, bg=P["topbar"])
        font_group.pack(side=s_end(), padx=(18, 0))
        tk.Label(font_group, text=T("font_label"), bg=P["topbar"], fg=P["muted"],
                 font=ui_font(9, "bold")).pack(side=s_start(), padx=(8, 8))
        opts = font_options(self)
        self._font_values = {label: value for value, label in opts}
        current = next((lbl for value, lbl in opts if value == self.font_choice), opts[0][1])
        self.font_var = tk.StringVar(value=current)
        fbox = ttk.Combobox(font_group, textvariable=self.font_var, state="readonly", style="Top.TCombobox",
                            values=[lbl for _, lbl in opts], width=max(12, max(len(l) for _, l in opts) - 2))
        fbox.pack(side=s_start())
        fbox.bind("<<ComboboxSelected>>", self._font_selected)
        theme_group = tk.Frame(inner, bg=P["topbar"])
        theme_group.pack(side=s_end(), padx=(18, 0))
        tk.Label(theme_group, text=T("theme_label"), bg=P["topbar"], fg=P["muted"],
                 font=ui_font(9, "bold")).pack(side=s_start(), padx=8)
        self._segmented(theme_group, [("light", T("theme_light")), ("dark", T("theme_dark"))],
                        self.theme, lambda v: self._setting_clicked(theme=v)).pack(side=s_start())

    # ---------- control card helpers ----------
    def _block_title(self, parent, text, info=None, gloss_text=None):
        """Small caps title of a block of the control card (text + gloss + (i) button). Returns the row frame."""
        row = tk.Frame(parent, bg=P["card"])
        tk.Label(row, text=text, bg=P["card"], fg=P["muted"], font=ui_font(8, "bold")).pack(side=s_start())
        if gloss_text:
            gloss_label(row, gloss_text, P["card"], P["muted"]).pack(side=s_start(), padx=(6, 0))
        if info:
            info_button(row, info, P["card"]).pack(side=s_start(), padx=8)
        return row

    def _build_controls(self, host):
        """Compact control area: ONE top row (scenario | load | import | resets | Calculate) with its quiet note
        line, and below it ONE horizontal row of the four weights (value, Cost/Benefit switch, share bar)
        followed by the sum indicator."""
        A, J = a_start(), j_start()
        card, body = make_card(host)
        card.grid(row=1, column=0, sticky="ew", pady=(0, 4))
        self._controls = card                                  # layout anchor (tests / screenshots)
        g = tk.Frame(body, bg=P["card"])
        g.pack(fill="x")
        N = 6
        for i, (wt, mn) in enumerate(((4, 0), (2, 0), (4, 0), (2, 0), (2, 0), (0, 0))):
            g.columnconfigure(mirror(i, N), weight=wt, uniform="ctl" if wt else "", minsize=sc(150) if i == 5 else 0)
        g.rowconfigure(2, minsize=sc(28))                      # the note line never changes the height of the card
        gap = sc(8)
        def at(first, n=1):
            cols = [mirror(i, N) for i in range(first, first + n)]
            return dict(column=min(cols), columnspan=n)
        def pad(first, n=1):
            return dict(padx=(0, gap) if not is_rtl() else (gap, 0))
        bind_resize(g, lambda e: self._fit_notes(e.width))

        # row 0: block titles
        self._block_title(g, T("sec_scenario"), "scenario").grid(row=0, sticky="ew", **at(0, 2), **pad(0))
        self._block_title(g, T("sec_data"), "csv").grid(row=0, sticky="ew", **at(2, 3), **pad(2))
        # row 1: scenario list | load | import | resets | Calculate
        self.scenario_var = tk.StringVar()
        cb = ttk.Combobox(g, textvariable=self.scenario_var, values=[scn_label(i) for i in SCENARIOS],
                          state="readonly", justify=J)
        cb.grid(row=1, sticky="ew", pady=(4, 0), ipady=2, **at(0), **pad(0))
        cb.bind("<<ComboboxSelected>>", lambda e: self._update_scn_gloss())
        ttk.Button(g, text=T("btn_load_scenario"), style="Ghost.TButton", command=self.load_scenario
                   ).grid(row=1, sticky="ew", pady=(4, 0), **at(1), **pad(1))
        ttk.Button(g, text=T("btn_load_csv"), style="Ghost.TButton", command=self.load_csv
                   ).grid(row=1, sticky="ew", pady=(4, 0), **at(2), **pad(2))
        ttk.Button(g, text=T("btn_reset_w"), style="Ghost.TButton", command=self.reset_weights
                   ).grid(row=1, sticky="ew", pady=(4, 0), **at(3), **pad(3))
        ttk.Button(g, text=T("btn_reset"), style="GhostDanger.TButton", command=self.reset_defaults
                   ).grid(row=1, sticky="ew", pady=(4, 0), **at(4), **pad(4))
        ttk.Button(g, text=T("btn_calculate"), style="Accent.TButton", command=self.calculate
                   ).grid(row=1, sticky="ew", pady=(4, 0), ipady=2, **at(5))
        # row 2: quiet notes (scenario note | what is loaded + data check | cache line)
        self.scn_gloss = tk.Label(g, text="", bg=P["card"], fg=P["muted"], font=ui_font(9), anchor=A, justify=J,
                                  wraplength=300)
        self.scn_gloss.grid(row=2, sticky="new", pady=(3, 0), **at(0, 2), **pad(0))
        nf = tk.Frame(g, bg=P["card"])
        nf.grid(row=2, sticky="new", pady=(3, 0), **at(2, 3), **pad(2))
        nf.columnconfigure(mirror(0, 2), weight=3)
        nf.columnconfigure(mirror(1, 2), weight=2)
        self.load_lbl = tk.Label(nf, text="", bg=P["card"], fg=P["muted"], font=ui_font(9), anchor=A, justify=J,
                                 wraplength=420)
        self.load_lbl.grid(row=0, column=mirror(0, 2), sticky="ew")
        self.load_lbl.grid_remove()
        self._load_shown, self._load_key = False, None
        self.dq_lbl = tk.Label(nf, text="", bg=P["card"], fg=P["muted"], font=ui_font(9), anchor=A, justify=J,
                               wraplength=420)
        self.dq_lbl.grid(row=0, column=mirror(1, 2), sticky="ew")
        self.dq_lbl.grid_remove()
        self._dq_key = None
        self.cache_lbl = tk.Label(g, text="", bg=P["card"], fg=P["muted"], anchor=A, justify=J, font=ui_font(8),
                                  wraplength=sc(170))
        self.cache_lbl.grid(row=2, sticky="new", pady=(3, 0), **at(5))                  # calm status / cache line

        # -- weights: one horizontal row --
        wt = self._weights_block = tk.Frame(body, bg=P["card"])         # hidden on the Charts / Recommendations tabs
        wt.pack(fill="x", pady=(4, 0))
        trow = self._block_title(wt, T("sec_weights"), "weights", Gd("sec_weights"))
        trow.pack(fill="x")
        self.sum_label = tk.Label(trow, text="", bg=P["card"], anchor=A, font=ui_font(10, "bold"))
        self.sum_label.pack(side=s_start(), padx=(6, 0))
        tk.Label(trow, text=T("dir_legend"), bg=P["card"], fg=P["muted"], font=ui_font(8, text=T("dir_legend"))
                 ).pack(side=s_end())
        info_button(trow, "direction", P["card"]).pack(side=s_end(), padx=8)
        wf = tk.Frame(wt, bg=P["card"])
        wf.pack(fill="x", pady=(4, 0))
        self.w_vars = {}
        self.w_bars, self.w_pct, self.dir_segs = {}, {}, {}
        for i, key in enumerate(KEYS):
            wf.columnconfigure(i, weight=1, uniform="wcol")
            cell = tk.Frame(wf, bg=P["card"])
            cell.grid(row=0, column=mirror(i, len(KEYS)), sticky="ew", padx=(0, 14) if not is_rtl() else (14, 0))
            l0 = tk.Frame(cell, bg=P["card"])
            l0.pack(fill="x")
            tk.Label(l0, text="●", fg=CRIT_COLORS[key], bg=P["card"], font=ui_font(10)).pack(side=s_start())
            tk.Label(l0, text=Lc(key), fg=P["text"], bg=P["card"], font=ui_font(9)).pack(side=s_start(), padx=(4, 0))
            tk.Label(l0, text=Gd("short_" + key), fg=P["muted"], bg=P["card"], font=ui_font(8)
                     ).pack(side=s_start(), padx=(4, 0))
            self.w_pct[key] = tk.Label(l0, text="", width=5, bg=P["card"], fg=P["muted"], font=ui_font(8),
                                       anchor="e" if not is_rtl() else "w")
            self.w_pct[key].pack(side=s_end())
            l1 = tk.Frame(cell, bg=P["card"])
            l1.pack(fill="x", pady=(3, 0))
            var = tk.StringVar(value=self._weights_text.get(key, "0.25"))
            var.trace_add("write", lambda *_: self.update_weight_sum())
            ttk.Entry(l1, textvariable=var, width=6, justify="center").pack(side=s_start())
            self.w_vars[key] = var
            seg = SegControl(l1, [("cost", T("dir_tag_cost")), ("benefit", T("dir_tag_benefit"))],    # Cost / Benefit switch
                             dict(CRITERIA)[key], lambda v, k=key: self._set_direction(k, v), P["card"], size=8)
            seg.pack(side=s_start(), padx=(8, 0))
            self.dir_segs[key] = seg
            self.w_bars[key] = ThinBar(cell, CRIT_COLORS[key], height=4)
            self.w_bars[key].pack(fill="x", pady=(3, 0))
        self.weight_bar = StackBar(wt, [CRIT_COLORS[k] for k in KEYS], height=sc(7))        # stacked bar
        self.weight_bar.pack(fill="x", pady=(5, 0))
        sumrow = trow                                                            # sum + hint + buttons share the title row
        tk.Label(sumrow, text=T("weights_hint"), bg=P["card"], fg=P["muted"], font=ui_font(8)
                 ).pack(side=s_start(), padx=(10, 0))
        self.norm_btn = ttk.Button(sumrow, text=T("btn_normalize"), style="Ghost.TButton",
                                   command=self.normalize_weights)                          # only while sum != 1.0
        self._norm_shown = False
        self.dir_auto_btn = ttk.Button(sumrow, text=T("btn_dir_auto"), style="Ghost.TButton",
                                       command=self.restore_directions)          # only while a type was changed by hand
        if not directions_are_auto():
            self.dir_auto_btn.pack(side=s_end())
        self.update_weight_sum()

    # ---------- main dashboard ----------
    def _kpi(self, parent, cell, caption, color, badge=None, sub_line=True):
        outer, body = make_card(parent, pad=(10, 5))
        row, col, span = cell
        outer.grid(row=row, column=min(mirror(c, 2) for c in range(col, col + span)), columnspan=span,
                   sticky="nsew", padx=3, pady=2)
        A = a_start()
        head = tk.Frame(body, bg=P["card"])
        head.pack(fill="x")
        cap = tk.Label(head, text=caption, bg=P["card"], fg=P["muted"], anchor=A, font=ui_font(8, "bold"))
        cap.pack(side=s_start())
        if badge:                                                   # "#1 WINNER" pill (becomes "#1" when narrow)
            pill = Badge(head, badge, P["card"], short="#1")
            pill.pack(side=s_end())
            def place_pill(e, state={"stacked": False}):
                room = e.width - cap.winfo_reqwidth() - 8
                pill.fit(room)
                stacked = room < pill._width(pill._shown())          # even "#1" does not fit beside the caption
                if stacked != state["stacked"]:
                    state["stacked"] = stacked
                    cap.pack_forget(); pill.pack_forget()
                    if stacked:                                      # caption on top, pill on its own line
                        cap.pack(side="top", anchor=A)
                        pill.pack(side="top", anchor=A, pady=(3, 0))
                    else:
                        cap.pack(side=s_start())
                        pill.pack(side=s_end())
            bind_resize(head, place_pill)
        v, sub = tk.StringVar(), tk.StringVar()
        vl = tk.Label(body, textvariable=v, bg=P["card"], fg=color, font=ui_font(13, "bold"), anchor=A, justify=j_start(),
                      wraplength=120)
        vl.pack(fill="x")
        labels = [vl]
        if sub_line:
            sl = tk.Label(body, textvariable=sub, bg=P["card"], fg=P["muted"], font=ui_font(8), anchor=A,
                          justify=j_start(), wraplength=120)
            sl.pack(fill="x")
            labels.append(sl)
        wrap_to(parent, labels, .5, 38, 60)
        return v, sub

    def _build_main(self, col):
        """Page frame: tab bar (+ export tools) -> control card -> ONE result page filling the rest of the window.
        The scroll container is only a safety net for windows that are too small; at the normal size nothing scrolls."""
        wrap = self._main_scroll = ScrollFrame(self, bg=P["content"], padding=(10, 4, 10, 0))
        wrap.grid(row=2, column=col, columnspan=2, sticky="nsew")
        host = wrap.inner
        host.columnconfigure(0, weight=1)
        host.rowconfigure(2, weight=1)
        A, J = a_start(), j_start()
        m = self._page_overview = tk.Frame(host, bg=P["content"])           # page 1: suppliers | ranking | winner + why
        for i, wt in enumerate(OVERVIEW_COLS):
            m.columnconfigure(mirror(i, 3), weight=wt, uniform="ov")
        m.rowconfigure(0, weight=1)

        # row 0: tabs (start) + data line + tools (end)
        bar = tk.Frame(host, bg=P["content"])
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        tab_opts = [("overview", T("tab_overview")), ("charts", T("tab_charts")), ("recs", T("tab_recs"))]
        if is_rtl():
            tab_opts.reverse()                                                # Overview is the right-most tab in Arabic
        self._tabs = SegControl(bar, tab_opts, self._tab, self._show_tab, P["content"],
                                enabled=("overview",), blocked=lambda: self._set_status(T("status_tab_locked")),
                                size=10)
        self._tabs.pack(side=s_start())
        btns = tk.Frame(bar, bg=P["content"])
        btns.pack(side=s_end())
        for text, cmd in ((T("btn_compare"), self.open_compare), (T("btn_export"), self.export_csv),
                          (T("btn_export_xlsx"), self.export_excel), (T("btn_export_pdf"), self.export_pdf)):
            ttk.Button(btns, text=text, style="Outline.TButton", command=cmd).pack(side=s_start(), padx=3)
        self.dash_sub = tk.Label(bar, text=T("dash_sub"), bg=P["content"], fg=P["muted"], anchor=A,
                                 font=ui_font(9))
        self.dash_sub.pack(side=s_start(), fill="x", expand=True, padx=14)
        self._build_controls(host)                                           # row 1: data, weights, sum, Calculate, cache
        m.grid(row=2, column=0, sticky="nsew")

        # guidance card (zeroed start / stale results): spans the ranking + result columns
        ecard, ebody = make_card(m)
        ecard.grid(row=0, column=min(mirror(1, 3), mirror(2, 3)), columnspan=2, sticky="new", padx=(8, 0) if not is_rtl() else (0, 8))
        self.empty_card = ecard
        erow = tk.Frame(ebody, bg=P["card"])
        erow.pack(fill="x")
        self.empty_title = tk.Label(erow, bg=P["card"], fg=P["text"], font=ui_font(13, "bold"))
        self.empty_title.pack(side=s_start())
        self.empty_title_gloss = tk.Label(erow, bg=P["card"], fg=P["muted"], font=ui_font(10))
        self.empty_title_gloss.pack(side=s_start(), padx=(8, 0))
        self.empty_msg = tk.Label(ebody, bg=P["card"], fg=P["text"], font=ui_font(10), anchor=A,
                                  justify=J, wraplength=620)
        self.empty_msg.pack(fill="x", pady=(8, 0))
        self.empty_gloss = tk.Label(ebody, bg=P["card"], fg=P["muted"], font=ui_font(9), anchor=A,
                                    justify=J, wraplength=620)
        self.empty_gloss.pack(fill="x", pady=(2, 8))
        self.empty_steps = tk.Label(ebody, bg=P["card"], fg=P["muted"], font=ui_font(10), anchor=A,
                                    justify=J)
        self.empty_steps.pack(fill="x")
        wrap_to(m, (self.empty_msg, self.empty_gloss), 10 / 14, 70, 240)

        # right column: winner / gap / count / average cards, then "why #1 leads"
        rcol = tk.Frame(m, bg=P["content"])
        rcol.grid(row=0, column=mirror(2, 3), sticky="nsew", padx=(4, 0) if not is_rtl() else (0, 4))
        rcol.columnconfigure(0, weight=1)
        rcol.rowconfigure(1, weight=1)
        kpis = tk.Frame(rcol, bg=P["content"])                              # KPI cards
        self.kpis = kpis
        kpis.grid(row=0, column=0, sticky="ew")
        kpis.columnconfigure(0, weight=1, uniform="kpi")
        kpis.columnconfigure(1, weight=1, uniform="kpi")
        self.k_best, self.k_best_sub = self._kpi(kpis, (0, 0, 1), T("kpi_best"), P["good"], badge=T("badge_winner"))
        self.k_lead, self.k_lead_sub = self._kpi(kpis, (0, 1, 1), T("kpi_lead"), P["link"])
        self.k_count, self.k_count_sub = self._kpi(kpis, (1, 0, 1), T("kpi_count"), P["text"])
        self.k_avg, self.k_avg_sub = self._kpi(kpis, (1, 1, 1), T("kpi_avg"), P["text"])

        info_box = tk.Frame(rcol, bg=P["content"])                          # "why #1 leads" card + optional note
        info_box.grid(row=1, column=0, sticky="nsew")
        self.info_box = info_box
        wcard, wbody = make_card(info_box, T("card_why"), None, info="why", gloss_text=Gd("card_why"), pad=(10, 6))
        wcard.pack(fill="both", expand=True, pady=(3, 0), padx=3)
        self.why_head, self.why_sub = tk.StringVar(), tk.StringVar()
        why1 = tk.Label(wbody, textvariable=self.why_head, bg=P["card"], fg=P["good"], anchor=a_start(),
                        justify=j_start(), font=ui_font(9, "bold"), wraplength=300)
        why1.pack(fill="x")
        why2 = tk.Label(wbody, textvariable=self.why_sub, bg=P["card"], fg=P["muted"], anchor=a_start(),
                        justify=j_start(), font=ui_font(8), wraplength=300)
        why2.pack(fill="x", pady=(1, 4))
        wrap_to(m, (why1, why2), OVERVIEW_COLS[2] / sum(OVERVIEW_COLS), 44, 160)
        self.why_chips = tk.Frame(wbody, bg=P["card"])                      # one chip per criterion
        self.why_chips.pack(fill="x")
        self.note_frame = tk.Frame(info_box, bg=P["note_bg"], highlightbackground=P["note_border"],
                                   highlightthickness=1)
        self.note_var = tk.StringVar()                                      # shown only for equal criteria
        note_lbl = tk.Label(self.note_frame, textvariable=self.note_var, bg=P["note_bg"], fg=P["note_fg"],
                            font=ui_font(8), anchor=A, justify=J, wraplength=300)
        note_lbl.pack(fill="x", padx=8, pady=4)
        self._note_src = ""
        wrap_to(m, (note_lbl,), OVERVIEW_COLS[2] / sum(OVERVIEW_COLS), 50, 160, after=self._render_note)

        # --- ranking card: table + score bars (aligned with the rows) ---
        card, body = make_card(m, T("card_rank"), None, info="ranking", gloss_text=Gd("card_rank"), pad=(8, 8))
        card.grid(row=0, column=mirror(1, 3), sticky="nsew", padx=4)
        self.rank_card = card
        inner = tk.Frame(body, bg=P["card"])
        inner.pack(fill="both", expand=True)
        inner.columnconfigure(mirror(0, 2), weight=1)
        inner.columnconfigure(mirror(1, 2), weight=0)
        inner.rowconfigure(0, weight=1)
        cols = ("rank", "name") + tuple(KEYS) + ("total",)
        frame, self.res_tree = make_tree(inner, cols, 3, autohide=True)
        frame.grid(row=0, column=mirror(0, 2), sticky="nsew")
        self.res_tree.heading("rank", text=T("col_rank"))
        self.res_tree.column("rank", anchor="center", stretch=False)
        self.res_tree.heading("name", text=T("col_supplier"))
        self.res_tree.column("name", width=78, minwidth=60, anchor="w", stretch=True)
        for key in KEYS:
            self.res_tree.heading(key, text=T("rk_" + key))
            self.res_tree.column(key, anchor="center", stretch=False)
        self.res_tree.heading("total", text=T("col_total"))
        self.res_tree.column("total", anchor="center", stretch=False)
        self._fit_result_columns()
        bind_resize(self.res_tree, lambda e: self.ranking and self._heading_h() != self._bars_top
                           and self._draw_bars())                                   # header height became known
        bars = tk.Frame(inner, bg=P["card"])
        bars.grid(row=0, column=mirror(1, 2), sticky="nsew", padx=(10, 0) if not is_rtl() else (0, 10))
        self.bars = tk.Canvas(bars, bg=P["card"], highlightthickness=0, height=96, width=sc(44), yscrollincrement=1)
        self.bars._own_scroll = True
        bsb = ttk.Scrollbar(bars, orient="vertical", command=self.bars.yview)
        self.bars.configure(yscrollcommand=auto_scroll(bsb))
        self.bars.pack(side="left", fill="both", expand=True)
        bsb.pack(side="right", fill="y")
        self._bars_job, self._bars_top = None, None
        bind_resize(self.bars, self._bars_resized)
        self.bars.bind("<Destroy>", lambda e: e.widget is self.bars and self._bars_job is not None
                       and self.after_cancel(self._bars_job))

        # --- supplier data card (left column: always visible, the input area) ---
        dcard, dbody = make_card(m, T("card_sup"), None, info="suppliers", gloss_text=Gd("card_sup"), pad=(8, 8))
        dcard.grid(row=0, column=mirror(0, 3), sticky="nsew", padx=(0, 4) if not is_rtl() else (4, 0))
        cols = ("name",) + tuple(KEYS)
        frame, self.sup_tree = make_tree(dbody, cols, 3, autohide=True)
        frame.pack(fill="both", expand=True)
        self.sup_tree.heading("name", text=T("col_supplier"))
        self.sup_tree.column("name", width=78, minwidth=60, anchor="w", stretch=True)
        for key, direction in CRITERIA:
            self.sup_tree.heading(key, text=sup_heading(key, direction))
            self.sup_tree.column(key, width=sc(46), anchor="center", stretch=False)
        self._fit_result_columns()
        form = tk.Frame(dbody, bg=P["card"])
        form.pack(fill="x", pady=(4, 0))
        self.entry_vars = [tk.StringVar(value=t) for t in self._entry_text]
        for i, (var, lbl) in enumerate(zip(self.entry_vars,
                                           [T("field_name")] + [Ls(k) for k in KEYS])):
            form.columnconfigure(i, weight=3 if i == 0 else 2)
            tk.Label(form, text=lbl, bg=P["card"], fg=P["muted"], font=ui_font(8, "bold")
                     ).grid(row=0, column=i, sticky="w", padx=2)
            ttk.Entry(form, textvariable=var, width=4).grid(row=1, column=i, padx=2, sticky="ew")
        acts = tk.Frame(form, bg=P["card"])
        acts.grid(row=2, column=0, columnspan=5, sticky="ew", pady=(4, 0))
        acts.columnconfigure((0, 1, 2, 3), weight=1, uniform="act")
        self.add_btn = ttk.Button(acts, text=T("btn_add"), style="Accent.TButton", command=self.add_supplier)
        self.add_btn.grid(row=0, column=mirror(0, 4), sticky="ew", padx=2)
        ttk.Button(acts, text=T("btn_edit"), command=self.edit_selected).grid(row=0, column=mirror(1, 4), sticky="ew", padx=2)
        ttk.Button(acts, text=T("btn_delete"), command=self.delete_selected).grid(row=0, column=mirror(2, 4), sticky="ew", padx=2)
        self.cancel_btn = ttk.Button(acts, text=T("btn_cancel"), command=self.cancel_edit)
        self.cancel_btn.grid(row=0, column=mirror(3, 4), sticky="ew", padx=2)
        self.edit_lbl = tk.Label(acts, text="", bg=P["card"], fg=P["accent"], font=ui_font(8, "bold"), anchor=a_start())
        self.edit_lbl.grid(row=1, column=0, columnspan=4, sticky="ew", pady=(2, 0))
        self.sup_tree.bind("<Double-1>", self._on_tree_dblclick)
        self._apply_edit_ui()

        ecard.lift()                                                      # the guidance card spans the result column too
        self._build_details(m)
        self._build_charts_page(host)
        self._build_recs_page(host)
        self._pages = {"overview": m, "charts": self._page_charts, "recs": self._page_recs}
        self._page_charts.grid(row=2, column=0, sticky="nsew")
        self._page_recs.grid(row=2, column=0, sticky="nsew")
        for name, page in self._pages.items():                           # only the selected tab's page is shown
            if name != self._tab:
                page.grid_remove()

    # ---------- tabs: Overview | Expanded Charts | Recommendations ----------
    def _update_tabs(self):
        """Charts / Recommendations are usable only while the results are up to date."""
        if not hasattr(self, "_tabs") or not self._tabs.winfo_exists():
            return
        ready = self._results_state == "ready"
        if not ready and self._tab != "overview":
            self._tab = "overview"
            self._show_page()
        self._tabs.set_state(self._tab, ("overview", "charts", "recs") if ready else ("overview",))

    def _show_tab(self, key):
        if self._results_state != "ready" and key != "overview":
            return self._set_status(T("status_tab_locked"))
        self._tab = key
        self._show_page()
        self._tabs.set_state(key, self._tabs.enabled)
        self._relayout()

    def _show_page(self):
        for name, page in self._pages.items():
            if name == self._tab:
                page.grid()
            else:
                page.grid_remove()
        wb = getattr(self, "_weights_block", None)               # the weights row is shown on Overview only (more room for results)
        if wb is not None and wb.winfo_exists():
            if self._tab == "overview":
                if not wb.winfo_ismapped():
                    wb.pack(fill="x", pady=(6, 0))
            elif wb.winfo_ismapped():
                wb.pack_forget()
        self.after_idle(self._refresh_pages)

    def _refresh_pages(self):
        """Fill the visible tab page from the current results (a hidden page is filled when it is opened)."""
        if self._results_state != "ready" or not self._last_view:
            return
        try:
            if self._tab == "charts":
                for c in (self.chart_stack, self.chart_cmp, self.chart_sc, self.chart_heat):
                    if c.dirty:
                        c.schedule()
            elif self._tab == "recs" and self._recs_shown is not self._last_view:
                self._fill_recs()
        except tk.TclError:
            pass

    def _recs_for_view(self):
        """(recommendations, profiles) of the current results; computed once per calculation and language."""
        view = self._last_view
        memo = self._recs_memo
        if memo and memo[0] is view and memo[1] == LANG:
            return memo[2], memo[3]
        ranking, stats, equal = view
        items = build_recommendations(ranking, self.last_weights, stats, equal)
        profiles = supplier_profiles(ranking, stats)
        self._recs_memo = (view, LANG, items, profiles)
        return items, profiles

    # ----- Expanded Charts page -----
    def _build_charts_page(self, host):
        """Expanded Charts: a 2 x 2 grid that fills the window - every chart sizes its rows to the room it is given."""
        page = self._page_charts = tk.Frame(host, bg=P["content"])
        for i in range(2):
            page.columnconfigure(mirror(i, 2), weight=1, uniform="chc")
            page.rowconfigure(i, weight=1, uniform="chr")
        px = lambda i: (0, 4) if (i == 0) != is_rtl() else (4, 0)
        mn = sc(110)
        # 1) stacked weighted contribution
        card, body = make_card(page, T("charts_stack_title"), None)
        card.grid(row=0, column=mirror(0, 2), sticky="nsew", padx=px(0), pady=(0, 4))
        leg = tk.Frame(body, bg=P["card"])
        leg.pack(fill="x", pady=(0, 2))
        self.chart_legend = {}
        for k in KEYS:
            lbl = tk.Label(leg, text="", bg=P["card"], fg=P["muted"], font=ui_font(8), compound="left")
            lbl.pack(side=s_start(), padx=(0, 12))
            self.chart_legend[k] = lbl
        self.chart_stack = ChartCanvas(body, self._paint_stack, self._charts_active)
        self.chart_stack.configure(height=mn)
        self.chart_stack.pack(fill="both", expand=True)
        # 2) #1 against one supplier (or the average) on every criterion
        card3, body3 = make_card(page, T("charts_cmp_title"), None)
        card3.grid(row=0, column=mirror(1, 2), sticky="nsew", padx=px(1), pady=(0, 4))
        pick = tk.Frame(body3, bg=P["card"])
        pick.pack(fill="x", pady=(0, 2))
        tk.Label(pick, text=T("charts_cmp_with"), bg=P["card"], fg=P["muted"], font=ui_font(8, "bold")
                 ).pack(side=s_start(), padx=(0, 8))
        self.cmp_pick_var = tk.StringVar()
        self.cmp_pick = ttk.Combobox(pick, textvariable=self.cmp_pick_var, state="readonly", width=26)
        self.cmp_pick.pack(side=s_start())
        self.cmp_pick.bind("<<ComboboxSelected>>", lambda e: self.chart_cmp.schedule())
        self._cmp_names, self._cmp_for = {}, None
        self.chart_cmp = ChartCanvas(body3, self._paint_cmp, self._charts_active)
        self.chart_cmp.configure(height=mn)
        self.chart_cmp.pack(fill="both", expand=True)
        # 3) cost vs performance map
        card4, body4 = make_card(page, T("charts_sc_title"), None)
        card4.grid(row=1, column=mirror(0, 2), sticky="nsew", padx=px(0), pady=(4, 0))
        self.chart_sc = ChartCanvas(body4, self._paint_scatter, self._charts_active)
        self.chart_sc.configure(height=mn)
        self.chart_sc.pack(fill="both", expand=True)
        # 4) heat map
        card2, body2 = make_card(page, T("charts_heat_title"), None)
        card2.grid(row=1, column=mirror(1, 2), sticky="nsew", padx=px(1), pady=(4, 0))
        self.chart_heat = ChartCanvas(body2, self._paint_heat, self._charts_active)
        self.chart_heat.configure(height=mn)
        self.chart_heat.pack(fill="both", expand=True)
        self.chart_note = tk.Label(page, text="", bg=P["content"], fg=P["muted"], font=ui_font(8), anchor=a_start())
        self.chart_note.grid(row=2, column=0, columnspan=2, sticky="ew")

    @staticmethod
    def _ink_for(hex_colour):
        """Readable text colour on a coloured segment (white on dark, near-black on light)."""
        h = str(hex_colour).lstrip("#")
        r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
        return "#0f172a" if (0.299 * r + 0.587 * g + 0.114 * b) > 150 else "#ffffff"

    def _refresh_cmp_choices(self):
        """Names for the 'compare #1 with' list: every other supplier (best first) + the average of all others."""
        ranking = self._chart_rows()
        names = {tr("charts_cmp_avg"): None}
        for r in ranking[1:]:
            names[D(f"{r['rank']}. {r['name']}")] = r["name"]
        self._cmp_names = names
        self.cmp_pick.configure(values=list(names))
        if self.cmp_pick_var.get() not in names:
            self.cmp_pick_var.set(next(iter(names)) if len(ranking) < 2 else D(f"{ranking[1]['rank']}. {ranking[1]['name']}"))

    def _chart_rows(self):
        ranking = self._last_view[0] if self._last_view else []
        return ranking[:MAX_BARS]

    @staticmethod
    def _mix(widget, c1, c2, t):
        a, b = _rgb(widget, c1), _rgb(widget, c2)
        return _hexc([a[i] + (b[i] - a[i]) * t for i in range(3)])

    def _paint_stack(self, c):
        """Weighted score of every supplier split by criterion: pill bar, segment = weight x score."""
        c.delete("all")
        rows = self._chart_rows()
        W, H = c.winfo_width(), c.winfo_height()
        if not rows or W < 200 or H < sc(60):
            return
        rtl = is_rtl()
        top = sc(2)
        rh = max(sc(13), min(sc(30), (H - 2 * top) / len(rows)))
        bh = max(sc(9), min(sc(18), int(rh * .78)))
        small = rh < sc(19)
        f = measure_font(self, 8 if small else 9)
        names = [D(f"{r['rank']}. " + (r["name"] if len(r["name"]) <= 24 else r["name"][:23] + "…")) for r in rows]
        lab = min(max(f.measure(t) for t in names) + 12, int(W * .34))
        val = f.measure("100.00") + 12
        bar_w = max(80, W - lab - val - 10)
        mx = (lambda x: W - x) if rtl else (lambda x: x)
        anc_l = "e" if rtl else "w"
        seg_font = ui_font(7 if bh < sc(13) else 8, "bold")
        for i, (r, name) in enumerate(zip(rows, names)):
            y = top + i * rh
            segs = [(self.last_weights[k] * r["norm"][k] / 100 * bar_w, CRIT_COLORS[k]) for k in KEYS]
            img = aa_segbar_image(self, bar_w, bh, segs, P["track"], P["card"], rtl)
            x0 = lab + 4
            left = mx(x0) - bar_w if rtl else x0
            c.create_image(left, y + (rh - bh) // 2, anchor="nw", image=img)
            acc = 0.0
            for (seg_w, col), k in zip(segs, KEYS):                  # the points each criterion adds, inside its segment
                txt = fnum(self.last_weights[k] * r["norm"][k], 1)
                if seg_w >= f.measure(txt) + 8:
                    cx = x0 + acc + seg_w / 2
                    c.create_text(mx(cx), y + rh / 2, text=txt, fill=self._ink_for(col), font=seg_font)
                acc += seg_w
            c.create_text(mx(0), y + rh / 2, anchor=anc_l, text=name, fill=str(P["text"]),
                          font=ui_font(8 if small else 9, "bold" if r["rank"] == 1 else "normal"))
            c.create_text(mx(x0 + bar_w + 8), y + rh / 2, anchor=anc_l, text=fnum(r["total"], 2), fill=str(P["text"]),
                          font=ui_font(8 if small else 9, "bold"))
        self._chart_note_update()

    def _paint_heat(self, c):
        """Criterion scores (0-100) of every supplier as rounded cells; greener = better, redder = worse."""
        c.delete("all")
        rows = self._chart_rows()
        W, H = c.winfo_width(), c.winfo_height()
        if not rows or W < 240 or H < sc(60):
            return
        rtl = is_rtl()
        head = sc(20)
        rh = max(sc(13), min(sc(32), (H - head - sc(2)) / len(rows)))
        small = rh < sc(19)
        fs = 8 if small else 9
        f = measure_font(self, fs)
        names = [D(f"{r['rank']}. " + (r["name"] if len(r["name"]) <= 24 else r["name"][:23] + "…")) for r in rows]
        lab = min(max(f.measure(t) for t in names) + 12, int(W * .30))
        ncol = len(KEYS) + 1
        gap = sc(4)
        cw = max(40, (W - lab - gap) // ncol - gap)
        ch = max(sc(9), int(rh - sc(3)))
        mx = (lambda x: W - x) if rtl else (lambda x: x)
        anc_l = "e" if rtl else "w"
        heads = [D(crit_short(k) + (" ↓" if dict(CRITERIA)[k] == "cost" else " ↑")) for k in KEYS] + [T("col_total")]
        col_x = [lab + gap + j * (cw + gap) for j in range(ncol)]
        for j, h in enumerate(heads):
            c.create_text(mx(col_x[j] + cw // 2), head // 2, text=h, fill=str(P["muted"]), font=ui_font(8, "bold"))
        for i, (r, name) in enumerate(zip(rows, names)):
            y = head + i * rh
            c.create_text(mx(0), y + rh / 2, anchor=anc_l, text=name, fill=str(P["text"]),
                          font=ui_font(fs, "bold" if r["rank"] == 1 else "normal"))
            vals = [r["norm"][k] for k in KEYS] + [r["total"]]
            for j, v in enumerate(vals):
                t = round(max(0.0, min(100.0, v)) / 5) / 20                    # 21 steps -> images are cached
                fill = (self._mix(self, P["chip_neg"], P["seg_bg"], t * 2) if t < .5
                        else self._mix(self, P["seg_bg"], P["chip_pos"], (t - .5) * 2))
                img = aa_image(self, cw, ch, min(sc(7), ch // 2), fill, P["card"])
                x = mx(col_x[j]) - cw if rtl else col_x[j]
                c.create_image(x, y + (rh - ch) / 2, anchor="nw", image=img)
                c.create_text(mx(col_x[j] + cw // 2), y + rh / 2, text=fnum(v, 1), fill=str(P["text"]),
                              font=ui_font(fs, "bold" if j == len(KEYS) else "normal"))

    def _paint_cmp(self, c):
        """#1 against one chosen supplier (default #2) or the average of the others: two bars per criterion (0-100)."""
        c.delete("all")
        rows = self._chart_rows()
        W, H = c.winfo_width(), c.winfo_height()
        if len(rows) < 2 or W < 300 or H < sc(80):
            return
        rtl = is_rtl()
        lead = rows[0]
        if self._cmp_for is not self._last_view:                      # first paint of these results: fill the pick list
            self._cmp_for = self._last_view
            self._refresh_cmp_choices()
        choice = self._cmp_names.get(self.cmp_pick_var.get(), "?")
        if choice is None or choice == "?":
            others = rows[1:]
            vs_name = tr("charts_cmp_avg_name")
            vs = {k: sum(r["norm"][k] for r in others) / len(others) for k in KEYS}
        else:
            other = next(r for r in rows if r["name"] == choice)
            vs_name, vs = f"#{other['rank']} {other['name']}", other["norm"]
        avg = {k: sum(r["norm"][k] for r in rows) / len(rows) for k in KEYS}
        f9, f9b = measure_font(self, 9), measure_font(self, 9, bold=True)
        dirs = dict(CRITERIA)
        labels = [D(f"{crit_short(k)} {'↓' if dirs[k] == 'cost' else '↑'}") for k in KEYS]
        lab = min(max(f9b.measure(t) for t in labels) + 16, int(W * .26))
        val, dl = f9b.measure("100.0") + 10, f9b.measure("+100.0") + 14
        bar_w = max(80, W - lab - val - dl - 14)
        top = sc(26)
        rh = max(sc(26), min(sc(58), (H - top - sc(2)) / len(KEYS)))
        gap = sc(3)
        bh = max(sc(6), min(sc(11), int((rh - sc(8) - gap) / 2)))
        mx = (lambda x: W - x) if rtl else (lambda x: x)
        anc = "e" if rtl else "w"
        dot = sc(10)

        def legend(x, colour, text, bold=True):
            """One legend entry (dot + text) starting at distance x from the start edge; returns the next x."""
            c.create_oval(mx(x) - dot if rtl else x, sc(6), mx(x) if rtl else x + dot, sc(6) + dot, fill=str(colour), outline="")
            c.create_text(mx(x + dot + sc(6)), sc(11), anchor=anc, text=D(text), fill=str(P["text"]),
                          font=ui_font(9, "bold" if bold else "normal"))
            return x + dot + sc(6) + (f9b if bold else f9).measure(text) + sc(22)
        x = legend(0, P["good"], f"#1 {lead['name']}")
        x = legend(x, P["accent"], vs_name)
        c.create_line(mx(x + 2), sc(5), mx(x + 2), sc(17), fill=str(P["muted"]), width=2)
        c.create_text(mx(x + sc(10)), sc(11), anchor=anc, text=D(tr("charts_cmp_avg_tick")), fill=str(P["muted"]), font=ui_font(9))
        for i, k in enumerate(KEYS):
            y = top + i * rh
            c.create_text(mx(0), y + rh // 2, anchor=anc, text=labels[i], fill=str(P["text"]), font=ui_font(9, "bold"))
            x0 = lab
            for j, (v, col) in enumerate(((lead["norm"][k], P["good"]), (vs[k], P["accent"]))):
                by = y + (rh - 2 * bh - gap) / 2 + j * (bh + gap)
                img = aa_bar_image(c, bar_w, bh, max(0.0, min(1.0, v / 100)), P["track"], col, P["card"], rtl)
                c.create_image(mx(x0) - bar_w if rtl else x0, by, anchor="nw", image=img)
                c.create_text(mx(x0 + bar_w + 8), by + bh // 2, anchor=anc, text=fnum(v, 1), fill=str(P["text"]),
                              font=ui_font(9, "bold" if j == 0 else "normal"))
            tx = mx(x0 + bar_w * avg[k] / 100)                                           # average of all suppliers
            c.create_line(tx, y + (rh - 2 * bh - gap) / 2 - sc(3), tx, y + (rh + 2 * bh + gap) / 2 + sc(3), fill=str(P["muted"]), width=2)
            d = lead["norm"][k] - vs[k]
            c.create_text(mx(x0 + bar_w + 8 + val), y + rh // 2, anchor=anc, text=("+" if d >= 0 else "") + fnum(d, 1),
                          fill=str(P["good"] if d > TIE_EPS else P["warn"] if d < -TIE_EPS else P["muted"]),
                          font=ui_font(9, "bold"))
        c.create_text(mx(x0 + bar_w + 8 + val), top - sc(8), anchor=anc, text=D(T("charts_cmp_delta")), fill=str(P["muted"]),
                      font=ui_font(8))

    def _paint_scatter(self, c):
        """Cost vs Performance map: x = cost & risk score, y = performance score (both 0-100, higher = better)."""
        c.delete("all")
        rows = self._chart_rows()
        W, H = c.winfo_width(), c.winfo_height()
        if not rows or W < 240 or H < sc(110) or not self.last_weights:
            return
        data = cost_performance_points(rows, self.last_weights)
        pts = data["points"]
        roomy = H >= sc(240)
        f9 = measure_font(self, 9)
        left, right, top = sc(46), sc(14), sc(8)
        bottom = sc(58) if roomy else sc(40)
        pw, ph = W - left - right, H - top - bottom
        X = lambda v: left + pw * max(0.0, min(100.0, v)) / 100
        Y = lambda v: top + ph * (1 - max(0.0, min(100.0, v)) / 100)
        c.create_rectangle(X(50), top, X(100), Y(50), fill=self._mix(self, P["card"], P["chip_pos"], .55), outline="")   # best-balance quadrant
        for t in (0, 25, 50, 75, 100):
            c.create_line(X(t), top, X(t), top + ph, fill=str(P["border"]), dash=(2, 3) if t not in (0, 50) else ())
            c.create_line(left, Y(t), left + pw, Y(t), fill=str(P["border"]), dash=(2, 3) if t not in (0, 50) else ())
            c.create_text(X(t), top + ph + sc(10), text=str(t), fill=str(P["muted"]), font=ui_font(8))
            c.create_text(left - sc(8), Y(t), anchor="e", text=str(t), fill=str(P["muted"]), font=ui_font(8))
        names = lambda keys: list_sep().join(crit_short(k).replace("%", "").strip() for k in keys)
        xn = names(data["x_keys"]) if data["x_keys"] else tr("col_total")
        yn = names(data["y_keys"]) if data["y_keys"] else tr("col_total")
        xt = tr("charts_sc_x", k=xn) if roomy else tr("charts_sc_xs", k=xn)
        yt = tr("charts_sc_y", k=yn) if roomy else yn
        c.create_text(left + pw / 2, H - (sc(22) if roomy else sc(8)), text=D(xt), fill=str(P["text"]), font=ui_font(8, "bold"))
        c.create_text(sc(10), top + ph / 2, text=D(yt), angle=90, fill=str(P["text"]), font=ui_font(8, "bold"))
        if roomy:
            c.create_text(left + pw / 2, H - sc(8), text=D(tr("charts_sc_legend")), fill=str(P["muted"]), font=ui_font(8))
        tot_lo, tot_hi = min(p["total"] for p in pts), max(p["total"] for p in pts)
        for p_ in sorted(pts, key=lambda q: -q["rank"]):                                  # winner is drawn last (on top)
            span = (p_["total"] - tot_lo) / (tot_hi - tot_lo) if tot_hi - tot_lo > 1e-9 else .5
            d = int((sc(18) if roomy else sc(14)) + span * (sc(14) if roomy else sc(8)))
            win = p_["rank"] == 1
            img = aa_dot(c, d, P["good"] if win else P["accent"], ring=P["card"])
            cx, cy = X(p_["x"]), Y(p_["y"])
            c.create_image(cx - d / 2, cy - d / 2, anchor="nw", image=img)
            c.create_text(cx, cy, text=str(p_["rank"]), fill="#ffffff", font=ui_font(8, "bold"))
        taken = []                                                                        # boxes already used (dots + labels)
        dots = {p_["rank"]: (X(p_["x"]), Y(p_["y"])) for p_ in pts}
        def free(box):
            x0, y0, x1, y1 = box
            if x0 < left or x1 > W - 2 or y0 < 2 or y1 > top + ph + sc(14):
                return False
            if any(not (x1 < b[0] or x0 > b[2] or y1 < b[1] or y0 > b[3]) for b in taken):
                return False
            return not any(abs((x0 + x1) / 2 - dx) < (x1 - x0) / 2 + sc(9) and abs((y0 + y1) / 2 - dy) < (y1 - y0) / 2 + sc(9)
                           for dx, dy in dots.values())
        for dx, dy in dots.values():
            taken.append((dx - sc(9), dy - sc(9), dx + sc(9), dy + sc(9)))
        for p_ in sorted(pts, key=lambda q: q["rank"]):                                   # names of the top three
            if p_["rank"] > 3:
                continue
            cx, cy = X(p_["x"]), Y(p_["y"])
            label = D(p_["name"])
            wl, hl = f9.measure(label), sc(13)
            for dx, dy, anchor in ((sc(14), 0, "w"), (-sc(14), 0, "e"), (0, -sc(16), "s"), (0, sc(16), "n")):
                if anchor == "w":
                    box = (cx + dx, cy - hl / 2, cx + dx + wl, cy + hl / 2)
                elif anchor == "e":
                    box = (cx + dx - wl, cy - hl / 2, cx + dx, cy + hl / 2)
                elif anchor == "s":
                    box = (cx - wl / 2, cy + dy - hl, cx + wl / 2, cy + dy)
                else:
                    box = (cx - wl / 2, cy + dy, cx + wl / 2, cy + dy + hl)
                if free(box) or (dx, dy, anchor) == (0, sc(16), "n"):
                    taken.append(box)
                    c.create_text(cx + dx, cy + dy, anchor=anchor, text=label, fill=str(P["text"]),
                                  font=ui_font(8 if not roomy else 9, "bold" if p_["rank"] == 1 else "normal"))
                    break

    def _chart_note_update(self):
        total = len(self._last_view[0]) if self._last_view else 0
        shown = min(total, MAX_BARS)
        self.chart_note.config(text=D(tr("charts_top_note", n=shown, total=total)) if total > shown else "")
        for k in KEYS:
            w = self.last_weights.get(k, 0)
            self.chart_legend[k].config(text=D(f"●  {crit_short(k)}  {fnum(w * 100, 0)}%"), fg=CRIT_COLORS[k])

    # ----- Recommendations page -----
    def _build_recs_page(self, host):
        """Recommendations: left = #1 vs #2 comparison + supplier profiles, right = the recommendation list."""
        page = self._page_recs = tk.Frame(host, bg=P["content"])
        for i, wt in enumerate((5, 6)):
            page.columnconfigure(mirror(i, 2), weight=wt, uniform="rcc")
        page.rowconfigure(0, weight=0)
        page.rowconfigure(1, weight=1)
        lp = (0, 4) if not is_rtl() else (4, 0)
        rp = (4, 0) if not is_rtl() else (0, 4)
        cc, cbody = make_card(page, T("cmp_card_title"), None)
        cc.grid(row=0, column=mirror(0, 2), sticky="nsew", padx=lp, pady=(0, 4))
        self.cmp_head = tk.Label(cbody, text="", bg=P["card"], fg=P["text"], font=ui_font(10, "bold"),
                                 anchor=a_start(), justify=j_start(), wraplength=420)
        self.cmp_head.pack(fill="x", pady=(0, 4))
        cframe, self.cmp_tree = make_tree(cbody, ("crit", "a", "b", "pts"), 4, autohide=True)
        cframe.pack(fill="x")
        for col, text, width, anc in (("crit", T("cmp_col_crit"), 110, "w"), ("a", "#1", 80, "center"),
                                      ("b", "#2", 80, "center"), ("pts", T("cmp_col_pts"), 90, "center")):
            self.cmp_tree.heading(col, text=text)
            self.cmp_tree.column(col, width=width, anchor=anc, stretch=col == "crit")
        self.cmp_sens = tk.Label(cbody, text="", bg=P["card"], fg=P["muted"], font=ui_font(9), anchor=a_start(),
                                 justify=j_start(), wraplength=420)
        self.cmp_sens.pack(fill="x", pady=(6, 0))
        card2, body2 = make_card(page, T("recs_profiles_title"))
        card2.grid(row=1, column=mirror(0, 2), sticky="nsew", padx=lp, pady=(4, 0))
        frame, self.prof_tree = make_tree(body2, ("rank", "name", "strong", "watch"), 5)
        frame.pack(fill="both", expand=True)
        for col, text, width, anc in (("rank", T("col_rank"), 44, "center"), ("name", T("col_supplier"), 110, "w"),
                                      ("strong", T("col_strength"), 140, "w"), ("watch", T("col_watch"), 180, "w")):
            self.prof_tree.heading(col, text=text)
            self.prof_tree.column(col, width=width, anchor=anc, stretch=col in ("strong", "watch"))
        card, body = make_card(page, T("recs_title"), None)
        card.grid(row=0, column=mirror(1, 2), rowspan=2, sticky="nsew", padx=rp)
        self.recs_box = tk.Frame(body, bg=P["card"])
        self.recs_box.pack(fill="both", expand=True)
        bind_resize(page, lambda e: self._wrap_recs(int(e.width * 6 / 11)))
        wrap_to(page, (self.cmp_head, self.cmp_sens), 5 / 11, 50, 200)

    def _wrap_recs(self, width):
        wl, changed = max(240, width - 100), False
        for row in self.recs_box.winfo_children():
            for w in row.winfo_children():
                if isinstance(w, tk.Label) and abs(int(float(w.cget("wraplength"))) - wl) >= 4:
                    w.config(wraplength=wl)
                    changed = True
        if changed:
            self._relayout()                       # the page got taller / shorter: refresh the scroll range

    def _fill_recs(self):
        items, profiles = self._recs_for_view()
        for w in self.recs_box.winfo_children():
            w.destroy()
        A, J = a_start(), j_start()
        look = {"ok": ("✓", "good", "badge_fg"), "info": ("i", "accent", "on_accent"), "warn": ("!", "warn", "badge_fg")}
        self._fill_compare(items)
        for it in [i for i in items if i.get("kind") != "sens"]:
            sym, fill, ink = look[it["level"]]
            row = tk.Frame(self.recs_box, bg=P["card"])
            row.pack(fill="x", pady=3)
            Badge(row, sym, P["card"], fill=fill, ink=ink, size=9).pack(side=s_start(), anchor="n", padx=(0, 10))
            tk.Label(row, text=D(it["text"]), bg=P["card"], fg=P["text"], anchor=A, justify=J, font=ui_font(10),
                     wraplength=max(240, int(self.winfo_width() * 6 / 11) - 130)).pack(side=s_start(), fill="x", expand=True)
        self._fill_tree(self.prof_tree, len(profiles),
                        lambda i: ((profiles[i][0], D(profiles[i][1]), D(profiles[i][2]), D(profiles[i][3])),
                                   ("best",) if profiles[i][0] == 1 else (("odd",) if i % 2 else ())))
        self.prof_tree.configure(height=min(len(profiles), 4))
        nf = measure_font(self, 9)
        self.prof_tree.column("name", width=min(260, max(110, max((nf.measure(p[1]) for p in profiles), default=0) + 20)))
        self._recs_shown = self._last_view

    @staticmethod
    def _signed(v):
        return ("+" if v >= 0 else "") + fnum(v, 2)

    def _fill_compare(self, items):
        """#1 against #2: the gap, one line per criterion, and the weight-sensitivity note."""
        ranking, _stats, _eq = self._last_view
        a, b = ranking[0], ranking[1]
        cmpd = compare_suppliers(ranking, a["name"], b["name"], self.last_weights)
        self.cmp_head.config(text=D(tr("cmp_head", a=a["name"], ta=fnum(a["total"], 2), b=b["name"],
                                       tb=fnum(b["total"], 2), gap=flead(cmpd["diff"]))))
        rows = cmpd["rows"]
        dirs = dict(CRITERIA)
        self.cmp_tree.heading("a", text=D(f"#1  {a['name']}"))
        self.cmp_tree.heading("b", text=D(f"#2  {b['name']}"))
        hf = measure_font(self, 9, bold=True)
        for col in ("a", "b"):                                   # long supplier names: the column grows, "Criterion" gives way
            self.cmp_tree.column(col, width=max(80, hf.measure(self.cmp_tree.heading(col, "text")) + 16))
        self._fill_tree(self.cmp_tree, len(rows), lambda i: (
            (D(f"{crit_short(rows[i]['key'])} {'↓' if dirs[rows[i]['key']] == 'cost' else '↑'}"),
             fmt_num(rows[i]["raw_a"]), fmt_num(rows[i]["raw_b"]), self._signed(rows[i]["w_a"] - rows[i]["w_b"])),
            ("odd",) if i % 2 else ()))
        self.cmp_tree.configure(height=len(rows))
        sens = next((i["text"] for i in items if i.get("kind") == "sens"), "")
        self.cmp_sens.config(text=D(sens))

    def _clear_pages(self):
        """Charts and recommendations vanish the moment the results are no longer valid."""
        if not hasattr(self, "chart_stack"):
            return
        for c in (self.chart_stack, self.chart_cmp, self.chart_sc, self.chart_heat):
            c.clear()
            c.configure(height=10)
        self.cmp_pick_var.set("")
        self.cmp_pick.configure(values=[])
        self._cmp_names, self._cmp_for = {}, None
        self.chart_note.config(text="")
        for k in KEYS:
            self.chart_legend[k].config(text="")
        for w in self.recs_box.winfo_children():
            w.destroy()
        self._fill_tree(self.prof_tree, 0, lambda i: None)
        self._fill_tree(self.cmp_tree, 0, lambda i: None)
        self.cmp_head.config(text="")
        self.cmp_sens.config(text="")
        self._recs_shown = None

    def _build_details(self, m):
        """Secondary section (collapsed at first): statistics table + formulas."""
        A, J = a_start(), j_start()
        card, card_in = rounded_frame(m)
        card.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(4, 0))
        self.details_card = card
        body = tk.Frame(card_in, bg=P["card"])
        body.pack(fill="x", padx=12, pady=3)
        head = tk.Frame(body, bg=P["card"])
        head.pack(fill="x")
        self.details_btn = tk.Button(head, bd=0, relief="flat", cursor="hand2", bg=P["card"], fg=P["text"],
                                     activebackground=P["card"], activeforeground=P["text"],
                                     font=ui_font(11, "bold"), highlightthickness=0, command=self.toggle_details)
        self.details_btn.pack(side=s_start())
        tk.Label(head, text=Gd("details_title"), bg=P["card"], fg=P["muted"], font=ui_font(9)
                 ).pack(side=s_start(), padx=(6, 0))
        info_button(head, "stats").pack(side=s_start(), padx=8)
        tk.Label(head, text=T("details_hint"), bg=P["card"], fg=P["muted"], font=ui_font(9)
                 ).pack(side=s_end())
        self.details_body = tk.Frame(body, bg=P["card"])
        c = self.details_body
        c.columnconfigure(mirror(0, 2), weight=3)
        c.columnconfigure(mirror(1, 2), weight=2)
        frame, self.stat_tree = make_tree(c, ("crit", "mean", "min", "max"), 4)
        frame.grid(row=0, column=mirror(0, 2), sticky="nsew")
        for col, t, w, anc in (("crit", T("col_criterion"), 150, "w"), ("mean", T("col_mean"), 80, "center"),
                               ("min", T("col_min"), 70, "center"), ("max", T("col_max"), 70, "center")):
            self.stat_tree.heading(col, text=t)
            self.stat_tree.column(col, width=w, anchor=anc)
        fbox = tk.Frame(c, bg=P["card"])
        fbox.grid(row=0, column=mirror(1, 2), sticky="nsew", padx=(0, 14) if is_rtl() else (14, 0))
        fh = tk.Frame(fbox, bg=P["card"])
        fh.pack(fill="x")
        tk.Label(fh, text=T("formulas_title"), bg=P["card"], fg=P["text"], font=ui_font(10, "bold")
                 ).pack(side=s_start())
        info_button(fh, "formulas").pack(side=s_start(), padx=8)
        tk.Label(fbox, justify=J, anchor=A, bg=P["card"], fg=P["muted"], font=ui_font(9), wraplength=330,
                 text=T("formulas")).pack(fill="x", pady=(8, 0))
        self._apply_details()

    def toggle_details(self):
        self._details_open = not self._details_open
        self._apply_details()

    def _apply_details(self):
        self.details_btn.config(text=D(("▾  " if self._details_open else "▸  ") + tr("details_title")))
        if self._details_open:
            self.details_body.pack(fill="x", pady=(8, 0))
        else:
            self.details_body.pack_forget()
        self._relayout()

    def _build_footer(self):
        foot = tk.Frame(self, bg=P["footer_bg"])
        foot.grid(row=3, column=0, columnspan=2, sticky="ew")
        tk.Label(foot, textvariable=self.status_var, bg=P["footer_bg"], fg=P["footer_muted"],
                 font=ui_font(9), anchor=a_start()).pack(side=s_start(), padx=20, pady=7)
        tk.Label(foot, text=T("sig_footer"), bg=P["footer_bg"], fg=P["footer_fg"],
                 font=ui_font(10, "bold")).pack(side=s_end(), padx=20, pady=7)

    # ---------- weights helpers ----------
    def _weight_value(self, key):
        """The number typed for one weight (0 when empty / invalid / negative)."""
        try:
            v = float(self.w_vars[key].get().replace(",", "."))
        except ValueError:
            return 0.0
        return v if math.isfinite(v) and v > 0 else 0.0

    def _draw_weight_bar(self):
        """Stacked bar with the relative size of the four weights + one thin bar (0-100 %) per criterion."""
        vals = [self._weight_value(k) for k in KEYS]
        for key, v in zip(KEYS, vals):
            if key in self.w_bars:
                self.w_bars[key].set(v)
                pct = f"{min(v, 9.99) * 100:.0f}%"
                if self.w_pct[key].cget("text") != pct:
                    self.w_pct[key].config(text=pct)
        self.weight_bar.set(vals)

    def update_weight_sum(self):
        """Live indicator: green when the weights add up to 1.0 (within tolerance)."""
        if len(self.w_vars) < len(KEYS):
            return                                          # window still being built
        self._draw_weight_bar()
        self._sync_state()
        try:
            total = sum(float(v.get().replace(",", ".")) for v in self.w_vars.values())
            if not math.isfinite(total):
                raise ValueError
        except ValueError:
            self.sum_label.config(text=T("sum_invalid"), fg=P["warn"])
            return self._show_normalize(False)
        ok = abs(total - 1.0) <= WEIGHT_TOL
        self._show_normalize(not ok and total > 0)
        self.sum_label.config(text=D(tr("sum_text", v=fnum(total, 4)) + ("  ✔" if ok else "  ⚠")),
                              fg=P["footer_ok"] if ok else P["warn"])

    def _show_normalize(self, show):
        """The small 'Normalize to 1.0' button is visible only while the weights do not add up to 1.0."""
        if show != self._norm_shown:
            self._norm_shown = show
            if show:
                self.norm_btn.pack(side=s_start(), padx=(14, 0))
            else:
                self.norm_btn.pack_forget()

    def read_weights(self):
        w = {}
        for key, var in self.w_vars.items():
            text = var.get().strip()
            if text == "":
                raise ValueError(tr("mb_w_empty", k=key))
            try:
                w[key] = float(text.replace(",", "."))
            except ValueError:
                raise ValueError(tr("mb_w_invalid", k=key, t=text))
            if not math.isfinite(w[key]):
                raise ValueError(tr("mb_w_invalid", k=key, t=text))
            if w[key] < 0:
                raise ValueError(tr("mb_w_negative"))
        return w

    def normalize_weights(self):
        """Scale the weights proportionally so that they sum to exactly 1.0."""
        try:
            w = self.read_weights()
        except ValueError as e:
            return alert("showerror", "mb_weights_title", text=str(e))
        total = sum(w.values())
        if total <= 0:
            return alert("showerror", "mb_weights_title", "mb_w_zero")
        keys = list(w)
        new = {k: round(w[k] / total, 4) for k in keys}
        new[keys[-1]] = round(1.0 - sum(new[k] for k in keys[:-1]), 4)   # fix rounding drift
        for k in keys:
            self.w_vars[k].set(f"{new[k]:g}")
        self._set_status(T("status_normalized"))

    # ---------- supplier table helpers ----------
    def _tree_values(self, s):
        return (D(s["name"]),) + tuple(fmt_num(s[k]) for k in KEYS)

    def _fill_tree(self, tree, n, row_at):
        """(Re)fill a Treeview with n rows; row_at(i) -> (values, tags). Up to FILL_SLICE rows are inserted at once,
        a bigger table continues in slices from the event loop, so the window never freezes on a huge list.
        A newer fill of the same table cancels the older one."""
        token = (self._fills[tree][0] + 1) if tree in self._fills else 1
        tree.delete(*tree.get_children())
        self._fills[tree] = [token, 0, n, row_at]
        self._fill_step(tree, token)

    def _fill_step(self, tree, token, all_now=False):
        state = self._fills.get(tree)
        if not state or state[0] != token:
            return
        if not tree.winfo_exists():                      # the window was rebuilt meanwhile
            return self._fills.pop(tree, None)
        _, i, n, row_at = state
        stop = n if all_now else min(i + FILL_SLICE, n)
        for j in range(i, stop):
            values, tags = row_at(j)
            tree.insert("", "end", values=values, tags=tags)
        state[1] = stop
        if stop < n:
            self.after(1, self._fill_step, tree, token)
        else:
            del self._fills[tree]

    def _finish_fill(self, tree):
        """Complete a table that is still being filled (before an action that depends on its row order)."""
        state = self._fills.get(tree)
        if state:
            self._fill_step(tree, state[0], all_now=True)

    def _tree_add(self, row):
        """Append ONE row to the supplier table (no full redraw)."""
        self._finish_fill(self.sup_tree)
        n = len(self.sup_tree.get_children())
        self.sup_tree.insert("", "end", tags=("odd",) if n % 2 else (), values=self._tree_values(row))
        self.sup_tree.see(self.sup_tree.get_children()[-1])

    def _refresh_suppliers(self):
        """Redraw the supplier table from self.suppliers (zebra rows)."""
        sup = self.suppliers
        self._fill_tree(self.sup_tree, len(sup), lambda i: (self._tree_values(sup[i]), ("odd",) if i % 2 else ()))
        self._sync_state()

    # ---------- actions ----------
    def load_scenario(self):
        name = self.scenario_var.get()
        self.scenario_id = next((i for i in SCENARIOS if scn_label(i) == name), self.scenario_id)
        sc = SCENARIOS[self.scenario_id]
        self._update_scn_gloss()
        self.suppliers = [parse_row(*s) for s in sc["suppliers"]]
        self._import_name, self._scn_ver = "", self.suppliers.version
        self.scenario_var.set(scn_label(self.scenario_id))
        self._end_edit(clear=self._edit_index is not None)
        self._refresh_suppliers()
        for k, v in sc["weights"].items():
            self.w_vars[k].set(f"{v:g}")
        self._sync_state()
        self._set_status(T("status_scenario", n=scenario_name(self.scenario_id)))

    def _refresh_dir_widgets(self):
        """After a Cost / Benefit change: switches, table headings and the 'restore' button follow CRITERIA."""
        for key, seg in self.dir_segs.items():
            seg.set_state(dict(CRITERIA)[key], seg.enabled)
        for key, direction in CRITERIA:
            self.sup_tree.heading(key, text=sup_heading(key, direction))
        auto = directions_are_auto()
        if auto and self.dir_auto_btn.winfo_manager():
            self.dir_auto_btn.pack_forget()
        elif not auto and not self.dir_auto_btn.winfo_manager():
            self.dir_auto_btn.pack(side=s_end())

    def _set_direction(self, key, direction):
        """Manual Cost / Benefit switch of one criterion (the old results become stale)."""
        if dict(CRITERIA)[key] == direction:
            return
        set_direction(key, direction)
        self._refresh_dir_widgets()
        self._sync_state()
        self._set_status(T("status_dir_changed", c=crit_label(key), d=T("dir_word_" + direction)))

    def restore_directions(self):
        """Back to the automatically detected types."""
        for key, direction in AUTO_DIRECTIONS.items():
            set_direction(key, direction)
        self._refresh_dir_widgets()
        self._sync_state()
        self._set_status(T("status_dir_auto"))

    def reset_weights(self):
        """Restore only the default weights; supplier data (and any edit in progress) is untouched."""
        for k, v in SCENARIOS[DEFAULT_SCENARIO]["weights"].items():
            self.w_vars[k].set(f"{v:g}")
        self._sync_state()
        self._set_status(T("status_reset_w_calc" if self._results_state == "stale" else "status_reset_w"))

    def reset_defaults(self):
        """Restore the default scenario (data + weights) after confirmation."""
        if not mbox.askyesno(tr("mb_reset_title"), tr("mb_reset_text")):
            return self._set_status(T("status_reset_cancel"))
        if self._job is not None:                      # an import still running must not repopulate the screen
            self._job.cancelled = True
        self._end_edit(clear=True)
        for v in self.entry_vars:
            v.set("")
        self.suppliers = []
        self._import_name, self._import_path, self._scn_ver = "", "", None
        self._eval_cache = EvalCache()                 # a full reset forgets the stored calculation too
        self._recs_memo = None
        self._details_open = False
        self.scenario_id = DEFAULT_SCENARIO
        for key, direction in AUTO_DIRECTIONS.items():
            set_direction(key, direction)
        self._refresh_dir_widgets()
        self.scenario_var.set(scn_label(DEFAULT_SCENARIO))
        self._update_scn_gloss()
        for k, v in SCENARIOS[DEFAULT_SCENARIO]["weights"].items():
            self.w_vars[k].set(f"{v:g}")
        self._refresh_suppliers()
        self._reset_results()
        self._apply_details()
        self._set_status(T("status_reset_done"))

    # ----- in-place editing -----
    def _apply_edit_ui(self):
        """Show/hide the edit-mode widgets (Save label, Cancel, 'Editing: x')."""
        idx = self._edit_index
        editing = idx is not None and 0 <= idx < len(self.suppliers)
        if not editing:
            self._edit_index = None
        self.add_btn.configure(text=T("btn_save") if editing else T("btn_add"))
        if editing:
            self.edit_lbl.configure(text=T("edit_label", n=self.suppliers[idx]["name"]))
            self.edit_lbl.grid()
            self.cancel_btn.grid()
        else:
            self.edit_lbl.configure(text="")
            self.edit_lbl.grid_remove()                    # no empty line: the table above gets the room
            self.cancel_btn.grid_remove()

    def _end_edit(self, clear=True):
        self._edit_index = None
        if clear:
            for v in self.entry_vars:
                v.set("")
        self._apply_edit_ui()

    def _on_tree_dblclick(self, event):
        if self.sup_tree.identify_row(event.y):
            self.edit_selected()

    def edit_selected(self):
        sel = self.sup_tree.selection()
        if not sel:
            return alert("showinfo", "mb_edit_title", "mb_edit_select")
        idx = self.sup_tree.index(sel[0])
        row = self.suppliers[idx]
        self._edit_index = idx
        self.entry_vars[0].set(row["name"])
        for var, k in zip(self.entry_vars[1:], KEYS):
            var.set(fmt_num(row[k]))
        self._apply_edit_ui()
        self._set_status("")   # the "Editing: ..." notice lives beside the buttons only

    def cancel_edit(self):
        if self._edit_index is None:
            return
        self._end_edit()
        self._set_status(T("status_edit_cancel"))

    def _save_edit(self, row):
        idx = self._edit_index
        self.suppliers[idx] = row
        self._end_edit()
        kids = self.sup_tree.get_children()
        if idx < len(kids):                                   # update just that row
            self.sup_tree.item(kids[idx], values=self._tree_values(row))
            self.sup_tree.selection_set(kids[idx])
        else:
            self._refresh_suppliers()
        self._sync_state()
        self._set_status(T("status_edit_saved_nocalc", n=row["name"]))

    def add_supplier(self):
        editing = self._edit_index is not None
        try:
            row = parse_row(*[v.get() for v in self.entry_vars])
            others = [x["name"].lower() for i, x in enumerate(self.suppliers)
                      if not (editing and i == self._edit_index)]
            if row["name"].lower() in others:
                raise ValueError(tr("mb_dup_name"))
        except ValueError as e:
            msg = str(e)
            return alert("showerror", "mb_invalid_supplier", text=msg[:1].upper() + msg[1:])
        if editing:
            return self._save_edit(row)
        self.suppliers.append(row)
        self._tree_add(row)                                   # one new row, no full redraw
        self._sync_state()
        for v in self.entry_vars:
            v.set("")
        self._set_status(T("status_added", n=row["name"]))

    def delete_selected(self):
        sel = self.sup_tree.selection()
        if not sel:
            return alert("showinfo", "mb_delete_title", "mb_delete_select")
        for i in sorted((self.sup_tree.index(item) for item in sel), reverse=True):
            del self.suppliers[i]
        if self._edit_index is not None:
            self._end_edit()
        self._refresh_suppliers()
        self._set_status(T("status_deleted"))

    def _choose_sheet(self, names):
        """Small modal window: pick which sheet to import when several contain supplier data."""
        dlg = tk.Toplevel(self)
        dlg.title(tr("sheet_title"))
        dlg.configure(bg=P["content"])
        dlg.transient(self)
        pad = tk.Frame(dlg, bg=P["content"])
        pad.pack(fill="both", expand=True, padx=18, pady=16)
        tk.Label(pad, text=T("sheet_text"), bg=P["content"], fg=P["text"], justify=j_start(),
                 anchor=a_start(), font=ui_font(10)).pack(fill="x")
        shown = {D(n): n for n in names}
        var = tk.StringVar(value=next(iter(shown)))
        box = ttk.Combobox(pad, textvariable=var, values=list(shown), state="readonly", width=34,
                           style="Dlg.TCombobox")
        box.pack(fill="x", pady=12)
        result = {"v": None}
        def ok():
            result["v"] = shown.get(var.get())
            dlg.destroy()
        row = tk.Frame(pad, bg=P["content"])
        row.pack(fill="x")
        ttk.Button(row, text=T("btn_ok"), style="Accent.TButton", command=ok).pack(side=s_start())
        ttk.Button(row, text=T("btn_cancel"), command=dlg.destroy).pack(side=s_start(), padx=8)
        dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)
        dlg.grab_set()
        self.wait_window(dlg)
        return result["v"]

    def load_csv(self, wait=False):
        """Import suppliers from an Excel (.xlsx) or CSV file. The file is read and fully validated on a worker
        thread, so the window never freezes (a progress window with Cancel appears for slow files). On any problem
        a message lists them and the current data stays unchanged. Nothing is calculated after the import.
        wait=True (scripts / tests) keeps handling window events until the import has finished."""
        if self._job is not None:                        # one import at a time
            return
        path = filedialog.askopenfilename(filetypes=[
            (tr("ft_data"), "*.xlsx *.xlsm *.csv"), ("Excel", "*.xlsx *.xlsm"),
            ("CSV", "*.csv"), ("All files", "*.*")])
        if not path:
            return
        self._import_path = path
        self._job = BackgroundJob(lambda job: read_suppliers_file(
            path, choose=lambda names: job.ask("sheet", names), progress=job.progress))
        self._set_status(T("status_reading", f=os.path.basename(path)))
        self.configure(cursor="watch")
        self._job.start()
        self._import_t0 = time.monotonic()               # the progress window follows REAL time (a busy window must not delay it)
        self._poll_import(0)
        while wait and self._job is not None:
            self.update()
            time.sleep(0.002)

    def _poll_import(self, waited):
        """GUI side of the import: handle one message from the worker, otherwise look again in a moment."""
        job = self._job
        if job is None:
            return
        try:
            kind, payload, reply = job.inbox.get_nowait()
        except queue.Empty:
            if (time.monotonic() - self._import_t0) * 1000 >= IMPORT_DIALOG_DELAY_MS:
                self._show_progress(job.rows)
            return self._later(waited)
        if kind == "ask":                                # several candidate sheets: the user picks one
            self._close_progress()
            reply["value"] = self._choose_sheet(payload[1])
            reply["event"].set()
            return self._later(waited)
        self._finish_import(kind, payload)

    def _later(self, waited):
        self.after(IMPORT_POLL_MS, self._poll_import, waited + IMPORT_POLL_MS)

    def _show_progress(self, rows):
        """Small modal window: 'Reading file...', rows checked so far, Cancel. Created only for slow files."""
        if self._import_dlg is None or not self._import_dlg.winfo_exists():
            dlg = self._import_dlg = tk.Toplevel(self)
            dlg.title(tr("import_title"))
            dlg.configure(bg=P["content"])
            dlg.transient(self)
            dlg.resizable(False, False)
            pad = tk.Frame(dlg, bg=P["content"])
            pad.pack(padx=22, pady=18)
            tk.Label(pad, text=T("status_reading", f=os.path.basename(self._import_path)), bg=P["content"],
                     fg=P["text"], font=ui_font(10, "bold"), justify=j_start()).pack(fill="x")
            self._import_lbl = tk.Label(pad, text="", bg=P["content"], fg=P["muted"], font=ui_font(9),
                                        justify=j_start())
            self._import_lbl.pack(fill="x", pady=(4, 0))
            bar = ttk.Progressbar(pad, mode="indeterminate", length=320)
            bar.pack(pady=12)
            bar.start(12)
            ttk.Button(pad, text=T("btn_cancel"), command=self._cancel_import).pack(side=s_end())
            dlg.protocol("WM_DELETE_WINDOW", self._cancel_import)
            try:
                dlg.wait_visibility()
                dlg.grab_set()                           # modal: the rest of the window waits
            except tk.TclError:
                pass
        self._import_lbl.configure(text=T("import_rows", n=f"{rows:,}"))

    def _close_progress(self):
        if self._import_dlg is not None and self._import_dlg.winfo_exists():
            self._import_dlg.destroy()
        self._import_dlg = None

    def _cancel_import(self):
        if self._job is not None:
            self._job.cancelled = True                   # the reader stops at its next progress check

    def _finish_import(self, kind, payload):
        job, self._job = self._job, None
        self._close_progress()
        self.configure(cursor="")
        if job.cancelled or isinstance(payload, UserCancelled):
            return self._set_status(T("status_import_cancel"))
        if kind == "error":
            return self._report_read_error(payload)
        self.suppliers = payload
        self._import_name, self._import_ver = os.path.basename(self._import_path), self.suppliers.version
        self._end_edit(clear=self._edit_index is not None)
        self._refresh_suppliers()
        self._set_status(T("status_csv_loaded", n=len(payload), p=os.path.basename(self._import_path)))

    def _report_read_error(self, e):
        """The ONE place that turns a file-reading problem into the status line + message box."""
        if isinstance(e, MissingLibrary):
            return self._missing_library(e)
        if isinstance(e, DataError):
            self._set_status(T("status_csv_rejected"))
            return alert("showerror", "mb_csv_title", text=format_problems(e.problems))
        alert("showerror", "mb_csv_title", "mb_csv_open", e=e)        # OSError and anything unexpected

    def _missing_library(self, e, saving=False):
        """Optional library (openpyxl / reportlab) not installed: explain instead of crashing."""
        self._set_status(T("status_missing_lib", pkg=e.pkg))
        alert("showwarning", "mb_missing_title", "mb_missing_" + e.pkg + ("_save" if saving else ""), pkg=e.pkg)

    def calculate(self, silent=False):
        """Validate inputs, compute and show the results. Returns True on success.
        With silent=True no message boxes are shown (used internally)."""
        def warn(kind, title_key, text_key=None, **fmt):
            if not silent:
                alert(kind, title_key, text_key, **fmt)
            return False

        # 1) nothing changed since the last calculation -> the results on screen are still right: do nothing
        if self._results_state == "ready" and self._calc_w == self._weights_sig() and self._sup_unchanged():
            self._set_status(T("status_calc_same"))
            return True
        suppliers = self.suppliers
        if not suppliers:
            return warn("showwarning", "mb_empty_title", "mb_empty_text")
        if len(suppliers) < 2:
            return warn("showwarning", "mb_few_title", "mb_few_text", n=len(suppliers))
        try:
            weights = self.read_weights()
        except ValueError as e:
            return warn("showerror", "mb_input_title", text=str(e))
        total = sum(weights.values())
        if not weights_are_valid(weights):
            return warn("showwarning", "mb_badw_title", "mb_badw_text", tol=WEIGHT_TOL,
                        total=fnum(total, 4), btn=tr("btn_normalize"))
        weights = {k: v / total for k, v in weights.items()}    # exact sum = 1 inside the tolerance
        # 2) same data + same weights as the stored evaluation (e.g. a change that was reverted) -> reuse it;
        #    anything different is calculated again from scratch
        t0 = time.perf_counter()
        key = (fingerprint(suppliers), tuple(weights[k] for k in KEYS) + directions_sig())
        view = self._eval_cache.get(key)
        reused = view is not None
        if not reused:
            view = evaluate(suppliers, weights)
            self._eval_cache.put(key, view)
        self.last_weights, self._last_view, self.ranking = weights, view, view[0]
        self._show_results(*view)
        self._results_state, self._calc_w = "ready", self._weights_sig()
        self._calc_fp, self._calc_ver = key[0], suppliers.version
        self._calc_origin, self._calc_ms = ("cache" if reused else "new"), round((time.perf_counter() - t0) * 1000)
        self._apply_results_state()
        self._set_status(T("status_calc_cache") if reused else
                         T("status_calc_new", n=len(suppliers), ms=self._calc_ms))
        return True

    def _fit_result_columns(self):
        """Ranking columns are never narrower than their header in the CURRENT font (compact, fixed widths)."""
        hf = measure_font(self, 9, bold=True)
        fit = lambda text, minimum: max(minimum, hf.measure(text) + 16)
        t = self.res_tree
        t.column("rank", width=fit(T("col_rank"), 36))
        for key in KEYS:
            t.column(key, width=fit(T("rk_" + key), 50))
        t.column("total", width=fit(T("col_total"), 54))
        sup = getattr(self, "sup_tree", None)
        try:
            if sup is not None and sup.winfo_exists():                         # supplier table: columns fit their headings
                for key in KEYS:
                    sup.column(key, width=max(sc(46), hf.measure(sup.heading(key, "text")) + 14))
                sup.column("name", minwidth=max(60, hf.measure(sup.heading("name", "text")) + 16))
        except tk.TclError:
            pass                                                               # the table of a previous build

    ROW_H = 23                                                     # = Treeview row height (Modern.Treeview)
    TABLE_ROWS = 10                                                # rows shown before the table scrolls

    def _rank_rows(self):
        return max(3, min(len(self.ranking), self.TABLE_ROWS))

    def _heading_h(self):
        """Height of the table's header strip: the side chart starts at the same y as the first row."""
        t = self.res_tree
        kids = t.get_children()
        if kids:
            bb = t.bbox(kids[0])
            if bb:
                return max(20, int(bb[1]))
        return 31

    def _bars_resized(self, _e):
        if self._bars_job is None:
            self._bars_job = self.after(50, self._bars_settled)

    def _bars_settled(self):
        self._bars_job = None
        try:
            self._draw_bars()
        except tk.TclError:
            pass

    def _draw_bars(self):
        """Horizontal pill bars (score / 100) in ranking order, lined up with the table rows."""
        c = self.bars
        c.delete("all")
        w, row_h, top = max(c.winfo_width(), 60), self.ROW_H, self._heading_h()
        self._bars_top = top
        shown = self.ranking[:MAX_BARS]                      # a huge list is not drawn bar by bar
        bar_w, bar_h = max(30, w - 6), sc(11)               # the number itself is the table's Total column
        for i, r in enumerate(shown):
            y = top + i * row_h
            frac = max(0.0, min(1.0, r["total"] / 100))
            img = aa_bar_image(c, bar_w, bar_h, frac, P["track"], P["good"] if r["rank"] == 1 else P["accent"],
                               P["card"], is_rtl())
            c.create_image(w - 2 - bar_w if is_rtl() else 2, y + (row_h - bar_h) // 2, anchor="nw", image=img)
        height = top + len(shown) * row_h + 4
        if len(self.ranking) > len(shown):
            c.create_text(2, height + 6, anchor="w", font=ui_font(8), fill=P["muted"],
                          text=T("bars_top", n=len(shown), total=len(self.ranking)))
            height += 18
        visible = top + self._rank_rows() * row_h + 4
        if int(c.cget("height")) != visible:
            c.configure(height=visible)
        c.configure(scrollregion=(0, 0, w, height))

    def _show_results(self, ranking, stats, equal):
        def row_at(i):
            r = ranking[i]
            vals = (("\u2605 1" if r["rank"] == 1 else r["rank"]), D(r["name"])) + tuple(fnum(r['norm'][k], 1) for k in KEYS) + (fnum(r['total'], 2),)
            return vals, ("best",) if r["rank"] == 1 else (("odd",) if i % 2 else ())
        self._fill_tree(self.res_tree, len(ranking), row_at)
        self.res_tree.configure(height=max(3, min(len(ranking), self.TABLE_ROWS)))     # every row visible (up to 10)
        best, second = ranking[0], ranking[1]
        totals = [r["total"] for r in ranking]
        self.k_best.set(D(best["name"]))
        self.k_best_sub.set(T("kpi_best_sub", s=fnum(best['total'], 2)))
        self.k_lead.set(flead(best['total'] - second['total']))
        tie = abs(best["total"] - second["total"]) < TIE_EPS
        self.k_lead_sub.set(T("kpi_tie_sub" if tie else "kpi_lead_sub", n=second["name"]))
        self.k_count.set(str(len(ranking)))
        self.k_count_sub.set(T("kpi_count_sub"))
        self.k_avg.set(fnum(sum(totals) / len(totals), 2))
        self.k_avg_sub.set(T("kpi_avg_sub", lo=fnum(min(totals), 2), hi=fnum(max(totals), 2)))
        if equal:                                   # warn about criteria that cannot separate suppliers
            sep = list_sep()
            self._note_src = tr("note_equal", names=sep.join(crit_label(k) for k in equal),
                                score=f"{EQUAL_SCORE:g}")
            self._render_note()
            self.note_frame.pack(fill="x", pady=(10, 0))
        else:
            self.note_frame.pack_forget()
        self._show_why(explain_lead(ranking, self.last_weights))
        self.stat_tree.delete(*self.stat_tree.get_children())
        for i, (key, direction) in enumerate(CRITERIA):
            m, lo, hi = stats[key]
            self.stat_tree.insert("", "end", tags=("odd",) if i % 2 else (), values=(
                D(f"{crit_short(key)} {'↓' if direction == 'cost' else '↑'}"), fnum(m, 2),
                fmt_num(lo), fmt_num(hi)))
        self._draw_bars()
        self._clear_pages()                                            # the previous calculation's charts / texts
        self._recs_shown = None
        self._chart_note_update()
        self._refresh_pages()

    def open_compare(self):
        """Open the head-to-head comparison window (uses the latest valid calculation)."""
        if not self._require_results():                # needs an up-to-date calculation
            return
        old = getattr(self, "_cmp", None)
        if old is not None and old.winfo_exists():
            old.destroy()
        self._cmp = CompareDialog(self, self.ranking, self.last_weights)
        self._set_status(T("status_compare"))

    def _export_failed(self, err):
        self._set_status(T("status_export_failed"))
        return alert("showwarning", "mb_export_fail_title", "mb_export_fail_text", e=err)

    def _export_done(self, path):
        self._set_status(T("status_export_done", p=path))
        alert("showinfo", "mb_export_ok_title", "mb_export_ok_text", p=path)

    def export_csv(self):
        """Save the ranking table + final scores (and the weights used) to a CSV file.
        The file always uses the same English column names so it can be re-used by other tools."""
        if not self._require_results():   # the file must match the results on screen
            return
        path = filedialog.asksaveasfilename(defaultextension=".csv", initialfile="supplier_results.csv",
                                            filetypes=[("CSV files", "*.csv")])
        if not path:
            return self._set_status(T("status_export_cancel"))
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:   # utf-8-sig: opens fine in Excel
                w = csv.writer(f)
                w.writerow(["rank", "name"] + KEYS + [f"{k}_score" for k in KEYS] + ["weighted_score"])
                for r in self.ranking:
                    w.writerow([r["rank"], r["name"]] + [r["raw"][k] for k in KEYS]
                               + [round(r["norm"][k], 2) for k in KEYS] + [round(r["total"], 2)])
                w.writerow([])
                w.writerow(["best_supplier", self.ranking[0]["name"], "gap_to_second",
                            round(self.ranking[0]["total"] - self.ranking[1]["total"], 2)])
                w.writerow(["weights_used"] + [f"{k}={round(self.last_weights[k], 6):g}" for k in KEYS])
        except OSError as e:
            return self._export_failed(e)
        self._export_done(path)


    def export_excel(self):
        """Save the results (ranking, criteria + weights, summary with the #1 vs #2 gap) as an Excel workbook."""
        if not self._require_results():
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="supplier_results.xlsx",
                                            filetypes=[(tr("ft_xlsx"), "*.xlsx")])
        if not path:
            return self._set_status(T("status_export_cancel"))
        ranking, stats, equal = self._last_view
        try:
            build_xlsx(path, ranking, stats, self.last_weights, equal)
        except MissingLibrary as e:
            return self._missing_library(e, saving=True)
        except OSError as e:
            return self._export_failed(e)
        self._export_done(path)

    def export_pdf(self):
        """Create the PDF report of the current results (needs the optional reportlab library)."""
        if not self._require_results():   # the report must match the results on screen
            return
        path = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile="supplier_report.pdf",
                                            filetypes=[("PDF files", "*.pdf")])
        if not path:
            return self._set_status(T("status_pdf_cancel"))
        ranking, stats, equal = self._last_view
        info = {}
        try:
            fallback = build_pdf(path, ranking, stats, self.last_weights, equal, family=FONT, info=info)
        except MissingLibrary as e:
            return self._missing_library(e)
        except Exception as e:            # file locked / no permission / any unexpected PDF problem
            self._set_status(T("status_pdf_failed"))
            return alert("showwarning", "mb_pdf_fail_title", "mb_pdf_fail_text", e=e)
        self._set_status(T("status_pdf_done", p=path))
        note = (tr("mb_pdf_font_note") if fallback else
                tr("mb_pdf_font_sub", a=info["requested"], b=info["used"]) if info.get("substituted") else "")
        alert("showinfo", "mb_pdf_ok_title", text=tr("mb_pdf_ok_text", p=path) + note)


def main():
    if sys.platform == "win32":          # sharper text on high-DPI Windows screens
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    SupplierApp(persist=True, **load_settings()).mainloop()


if __name__ == "__main__":
    main()
