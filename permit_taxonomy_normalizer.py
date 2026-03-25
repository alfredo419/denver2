"""
permit_taxonomy_normalizer.py
=============================
GovEx -- Permitting Data Quality Tool: Status Taxonomy Normalization
--------------------------------------------------------------------
This script reads a city's permit status terms -- along with their
definitions, owning departments, and pipeline position information --
and uses an AI language model to analyze them and propose three
alternative canonical taxonomies for staff review.

The script produces two output files:
  1. pipeline_visualization.html  -- a visual flowchart of the
                                     permitting pipeline reconstructed
                                     from the input data
  2. taxonomy_proposals.docx      -- three proposed canonical taxonomies,
                                     each with:
                                       - canonical label
                                       - definition
                                       - legacy terms that map to it
                                       - department(s) using those terms
                                       - a full legacy-to-canonical
                                         mapping appendix

SUPPORTED INPUT FORMATS
  - Excel (.xlsx): one row per status term, with columns for term,
    definition, department, and optionally stage, prior stage, next stage
  - Word (.docx): a table or structured list containing the same fields

REQUIREMENTS
  See requirements_taxonomy.txt. Install with:
    pip install -r requirements_taxonomy.txt

USAGE
  python permit_taxonomy_normalizer.py

  The script will walk you through file loading, field mapping, and
  API configuration interactively before any processing begins.

NOTES FOR GOVEX ANALYSTS
  - The prompts sent to the AI are the analytical heart of this script.
    They are clearly marked and heavily commented below. If the output
    taxonomies feel off for a particular city's context, the prompts
    are the first thing to adjust.
  - The script makes four AI calls in sequence: one to reconstruct the
    pipeline, one per taxonomy proposal (three total). Each call is
    logged to the console so you can see what was sent and received.
  - API keys are set in the CONFIGURATION section. Never commit a file
    containing a real API key to a public GitHub repository. Consider
    using environment variables instead (instructions in CONFIGURATION).
  - The Word output uses python-docx for generation. If you need to
    adjust fonts, colors, or layout, see the write_word_output()
    function at the bottom of this file.
"""

import os
import sys
import json
import re
import requests
import pandas as pd
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from openpyxl import load_workbook


# =============================================================================
# CONFIGURATION
# Set your preferred LLM provider and API key here before running.
# =============================================================================

# Choose your LLM provider: "anthropic" or "openai"
LLM_PROVIDER = "anthropic"

# API key for your chosen provider.
# SECURITY NOTE: Do not hardcode a real key here if this file will be
# shared or committed to a repository. Instead, set an environment
# variable and use os.getenv() as shown below:
#   ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY", "")
#   OPENAI_API_KEY    = os.getenv("OPENAI_API_KEY", "")
ANTHROPIC_API_KEY = ""
OPENAI_API_KEY    = ""

# Model to use for each provider.
# Anthropic: "claude-sonnet-4-20250514" is recommended for this task.
# OpenAI:    "gpt-4o" is recommended for this task.
ANTHROPIC_MODEL = "claude-sonnet-4-20250514"
OPENAI_MODEL    = "gpt-4o"

# Output file names. Both will be saved in the same directory as the
# input file unless you specify a full path.
OUTPUT_HTML = "pipeline_visualization.html"
OUTPUT_DOCX = "taxonomy_proposals.docx"

# Keywords used by auto-detection to identify relevant columns/fields.
# Update these if your city uses different terminology.
TERM_KEYWORDS       = ["term", "status", "label", "name", "title"]
DEFINITION_KEYWORDS = ["definition", "description", "meaning", "desc"]
DEPARTMENT_KEYWORDS = ["department", "dept", "agency", "division", "owner"]
STAGE_KEYWORDS      = ["stage", "step", "phase", "order", "sequence", "position"]
PRIOR_KEYWORDS      = ["prior", "previous", "before", "precedes", "predecessor"]
NEXT_KEYWORDS       = ["next", "after", "following", "succeeds", "successor"]


# =============================================================================
# LLM API CALLS
# =============================================================================

def call_llm(prompt, system_prompt=None):
    """
    Sends a prompt to the configured LLM provider and returns the
    response text. Handles both Anthropic and OpenAI APIs.

    All AI analysis in this script flows through this function, so
    switching providers only requires changing LLM_PROVIDER above.
    """
    if LLM_PROVIDER == "anthropic":
        return _call_anthropic(prompt, system_prompt)
    elif LLM_PROVIDER == "openai":
        return _call_openai(prompt, system_prompt)
    else:
        raise ValueError(f"Unknown LLM_PROVIDER: '{LLM_PROVIDER}'. "
                         f"Must be 'anthropic' or 'openai'.")


def _call_anthropic(prompt, system_prompt=None):
    """
    Calls the Anthropic Messages API.
    Documentation: https://docs.anthropic.com/en/api/messages
    """
    if not ANTHROPIC_API_KEY:
        raise ValueError(
            "ANTHROPIC_API_KEY is not set. Please add your API key to "
            "the CONFIGURATION section at the top of this script."
        )

    headers = {
        "x-api-key":         ANTHROPIC_API_KEY,
        "anthropic-version": "2023-06-01",
        "content-type":      "application/json",
    }
    body = {
        "model":      ANTHROPIC_MODEL,
        "max_tokens": 4096,
        "messages":   [{"role": "user", "content": prompt}],
    }
    if system_prompt:
        body["system"] = system_prompt

    response = requests.post(
        "https://api.anthropic.com/v1/messages",
        headers=headers,
        json=body,
        timeout=120,
    )
    response.raise_for_status()
    data = response.json()
    return data["content"][0]["text"]


def _call_openai(prompt, system_prompt=None):
    """
    Calls the OpenAI Chat Completions API.
    Documentation: https://platform.openai.com/docs/api-reference/chat
    """
    if not OPENAI_API_KEY:
        raise ValueError(
            "OPENAI_API_KEY is not set. Please add your API key to "
            "the CONFIGURATION section at the top of this script."
        )

    headers = {
        "Authorization": f"Bearer {OPENAI_API_KEY}",
        "Content-Type":  "application/json",
    }
    messages = []
    if system_prompt:
        messages.append({"role": "system", "content": system_prompt})
    messages.append({"role": "user", "content": prompt})

    body = {
        "model":      OPENAI_MODEL,
        "messages":   messages,
        "max_tokens": 4096,
    }

    response = requests.post(
        "https://api.openai.com/v1/chat/completions",
        headers=headers,
        json=body,
        timeout=120,
    )
    response.raise_for_status()
    data = response.json()
    return data["choices"][0]["message"]["content"]


# =============================================================================
# FILE LOADING -- FORMAT DETECTION
# =============================================================================

def load_input_file(file_path):
    """
    Detects whether the input file is Excel or Word and routes to the
    appropriate loader. Returns a list of dicts, one per status term,
    with keys normalized to lowercase.
    """
    suffix = Path(file_path).suffix.lower()

    if suffix in [".xlsx", ".xls"]:
        print("\nDetected Excel file.")
        return load_from_excel(file_path)
    elif suffix in [".docx", ".doc"]:
        print("\nDetected Word file.")
        return load_from_word(file_path)
    else:
        raise ValueError(
            f"Unsupported file format: '{suffix}'. "
            f"Please provide an Excel (.xlsx) or Word (.docx) file."
        )


# =============================================================================
# FILE LOADING -- EXCEL
# =============================================================================

def select_sheet(workbook_path):
    """
    Lists all sheets in the workbook and prompts the user to choose one
    if there are multiple. Single-sheet files are selected automatically.
    """
    wb     = load_workbook(workbook_path, read_only=True, data_only=True)
    sheets = wb.sheetnames
    wb.close()

    if len(sheets) == 1:
        print(f"  One sheet found: '{sheets[0]}' -- using it automatically.")
        return sheets[0]

    print("\n" + "="*60)
    print("SHEET SELECTION")
    print("="*60)
    print(f"\nThis file contains {len(sheets)} sheets:")
    for i, name in enumerate(sheets):
        print(f"  [{i}] {name}")

    while True:
        choice = input("\nWhich sheet contains your status terms? Enter number: ").strip()
        try:
            idx = int(choice)
            if 0 <= idx < len(sheets):
                return sheets[idx]
            print(f"  Please enter a number between 0 and {len(sheets)-1}.")
        except ValueError:
            print("  Please enter a valid number.")


def fix_merged_cells(workbook_path, sheet_name):
    """
    Detects merged cells, alerts the user, and unmerges + forward-fills
    on confirmation. Returns a pandas DataFrame.
    """
    wb = load_workbook(workbook_path, data_only=True)
    ws = wb[sheet_name]
    merged_ranges = list(ws.merged_cells.ranges)

    if not merged_ranges:
        wb.close()
        df = pd.read_excel(workbook_path, sheet_name=sheet_name, dtype=str)
        return df.fillna("")

    print(f"\n  {len(merged_ranges)} merged cell range(s) detected.")
    print("  Merged cells can cause data loss when reading the file.")
    confirm = input("  Unmerge and forward-fill? (y/n): ").strip().lower()

    if confirm != "y":
        print("  Proceeding without fixing merged cells. Some data may be missing.")
        wb.close()
        df = pd.read_excel(workbook_path, sheet_name=sheet_name, dtype=str)
        return df.fillna("")

    for merge_range in merged_ranges:
        top_left = ws.cell(row=merge_range.min_row,
                           column=merge_range.min_col).value
        ws.unmerge_cells(str(merge_range))
        for row in ws.iter_rows(
            min_row=merge_range.min_row, max_row=merge_range.max_row,
            min_col=merge_range.min_col, max_col=merge_range.max_col
        ):
            for cell in row:
                cell.value = top_left

    data = ws.values
    cols = next(data)
    df   = pd.DataFrame(data, columns=cols)
    wb.close()
    print(f"  {len(merged_ranges)} merged range(s) fixed.")
    return df.fillna("")


def load_from_excel(file_path):
    """
    Loads status term data from an Excel file. Handles sheet selection,
    merged cells, and column mapping interactively.
    """
    sheet_name = select_sheet(file_path)
    df         = fix_merged_cells(file_path, sheet_name)
    mapping    = map_columns(list(df.columns), source="Excel")

    records = []
    for _, row in df.iterrows():
        record = extract_record(row, mapping)
        if record.get("term", "").strip():
            records.append(record)

    print(f"\n  Loaded {len(records)} status terms from Excel.")
    return records


def map_columns(columns, source="Excel"):
    """
    Maps the logical field names this script needs to the actual column
    names in the file. Offers auto-detection with manual override.
    """
    print("\n" + "="*60)
    print(f"COLUMN MAPPING ({source})")
    print("="*60)
    print("\nAvailable columns:")
    for i, col in enumerate(columns):
        print(f"  [{i}] {col}")

    print("\nHow would you like to map columns?")
    print("  [1] Auto-detect")
    print("  [2] Manual mapping")
    choice = input("\nEnter 1 or 2: ").strip()

    if choice == "1":
        mapping = auto_detect_columns(columns)
        print("\nAuto-detected mapping:")
        for field, col in mapping.items():
            print(f"  {field:15s} -> {col if col else '(not found -- will be skipped)'}")
        confirm = input("\nDoes this look correct? (y/n): ").strip().lower()
        if confirm != "y":
            mapping = manual_map_columns(columns)
    else:
        mapping = manual_map_columns(columns)

    return mapping


def auto_detect_columns(columns):
    """
    Attempts to match column names to logical fields using keyword lists.
    """
    cols_lower = {c.lower(): c for c in columns}

    def find(keywords):
        for kw in keywords:
            for cl, co in cols_lower.items():
                if kw in cl:
                    return co
        return None

    return {
        "term":       find(TERM_KEYWORDS),
        "definition": find(DEFINITION_KEYWORDS),
        "department": find(DEPARTMENT_KEYWORDS),
        "stage":      find(STAGE_KEYWORDS),
        "prior":      find(PRIOR_KEYWORDS),
        "next":       find(NEXT_KEYWORDS),
    }


def manual_map_columns(columns):
    """
    Prompts the user to select a column index for each logical field.
    """
    fields = {
        "term":       "Status term / label (required)",
        "definition": "Definition or description (recommended)",
        "department": "Department or agency (recommended)",
        "stage":      "Stage number or name (optional)",
        "prior":      "Prior stage (optional)",
        "next":       "Next stage (optional)",
    }
    mapping = {}
    for key, label in fields.items():
        print(f"\n  {label}")
        val = input("  Column number, or Enter to skip: ").strip()
        if val == "":
            mapping[key] = None
        else:
            try:
                mapping[key] = columns[int(val)]
            except (ValueError, IndexError):
                print("  Invalid -- skipping.")
                mapping[key] = None
    return mapping


def extract_record(row, mapping):
    """
    Extracts a single status term record from a dataframe row using
    the provided column mapping.
    """
    def get(field):
        col = mapping.get(field)
        if not col:
            return ""
        val = str(row.get(col, "")).strip()
        return "" if val.lower() in ["nan", "none"] else val

    return {
        "term":       get("term"),
        "definition": get("definition"),
        "department": get("department"),
        "stage":      get("stage"),
        "prior":      get("prior"),
        "next":       get("next"),
    }


# =============================================================================
# FILE LOADING -- WORD
# =============================================================================

def load_from_word(file_path):
    """
    Loads status term data from a Word document. The script looks for
    tables first (preferred structure), then falls back to reading
    paragraphs and asking the AI to parse them.

    Word documents vary enormously in structure, so this function is
    more heuristic than the Excel loader. The AI fallback handles cases
    where the data is in prose or a non-standard table layout.
    """
    doc    = Document(file_path)
    tables = doc.tables

    if tables:
        print(f"\n  Found {len(tables)} table(s) in the Word document.")
        if len(tables) == 1:
            print("  Using the only table found.")
            selected_table = tables[0]
        else:
            print("  Which table contains your status terms?")
            for i, t in enumerate(tables):
                headers = [cell.text.strip() for cell in t.rows[0].cells]
                print(f"  [{i}] Columns: {', '.join(headers[:6])}")
            while True:
                choice = input("\n  Enter table number: ").strip()
                try:
                    selected_table = tables[int(choice)]
                    break
                except (ValueError, IndexError):
                    print("  Invalid -- try again.")

        return parse_word_table(selected_table)

    else:
        print("\n  No tables found in the Word document.")
        print("  Attempting to parse document text using AI...")
        full_text = "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
        return parse_word_text_with_ai(full_text)


def parse_word_table(table):
    """
    Reads a Word table and maps its columns to logical fields.
    The first row is assumed to be a header row.
    """
    headers = [cell.text.strip() for cell in table.rows[0].cells]
    mapping = map_columns(headers, source="Word table")
    records = []

    for row in table.rows[1:]:
        cells  = [cell.text.strip() for cell in row.cells]
        row_dict = dict(zip(headers, cells))
        record   = extract_record(row_dict, mapping)
        if record.get("term", "").strip():
            records.append(record)

    print(f"\n  Loaded {len(records)} status terms from Word table.")
    return records


def parse_word_text_with_ai(text):
    """
    Uses the AI to extract structured status term records from
    unstructured Word document text.

    This is a fallback for documents that don't use tables. The AI is
    asked to return JSON, which the script then parses.

    NOTE FOR GOVEX ANALYSTS: If cities tend to use a particular
    document structure (e.g., a numbered list with term in bold followed
    by a definition), you can make this prompt more specific to improve
    extraction accuracy.
    """
    # -------------------------------------------------------------------------
    # PROMPT: Word document text extraction
    # Purpose: Parse unstructured text into structured term records.
    # The AI is asked to return only valid JSON -- no preamble or markdown.
    # If extraction is unreliable for a particular city's document format,
    # adjust the instructions below or add an example of the expected format.
    # -------------------------------------------------------------------------
    prompt = f"""
You are a data extraction assistant. The following text is from a Word document
containing permit status terms used by a city government. Each term may have an
associated definition, department, stage number, prior stage, and next stage.

Please extract all status terms from this text and return them as a JSON array.
Each item in the array should have these keys:
  "term"       -- the status label or name
  "definition" -- the definition or description (empty string if not found)
  "department" -- the owning department or agency (empty string if not found)
  "stage"      -- stage number or name in the pipeline (empty string if not found)
  "prior"      -- the prior stage name or term (empty string if not found)
  "next"       -- the next stage name or term (empty string if not found)

Return ONLY the JSON array. No explanation, no markdown, no preamble.

Document text:
{text}
"""
    print("  Sending document text to AI for extraction...")
    response = call_llm(prompt)

    try:
        clean    = re.sub(r"```json|```", "", response).strip()
        records  = json.loads(clean)
        print(f"  AI extracted {len(records)} status terms.")
        return records
    except json.JSONDecodeError:
        print("  WARNING: AI response could not be parsed as JSON.")
        print("  Raw response saved to 'ai_extraction_debug.txt' for review.")
        with open("ai_extraction_debug.txt", "w") as f:
            f.write(response)
        return []


# =============================================================================
# AI ANALYSIS -- PIPELINE RECONSTRUCTION
# =============================================================================

def reconstruct_pipeline(records):
    """
    Sends all status term records to the AI and asks it to reconstruct
    the permitting pipeline sequence -- that is, to determine what order
    the stages occur in, from intake through approval (or rejection).

    Returns the AI's pipeline analysis as a structured dict containing:
      - "sequence": ordered list of stage names
      - "reasoning": the AI's explanation of how it determined the order
      - "ambiguities": any terms or transitions that were unclear

    NOTE FOR GOVEX ANALYSTS: This prompt is asking the AI to do genuine
    analytical reasoning -- inferring sequence from definitions, prior/next
    fields, and domain knowledge about permitting. If the AI's sequence
    seems wrong for a particular city, check whether the prior/next stage
    fields were populated in the input data. Richer input = better output.
    """
    terms_text = format_records_for_prompt(records)

    # -------------------------------------------------------------------------
    # PROMPT: Pipeline reconstruction
    # Purpose: Determine the correct sequence of permit stages.
    # The AI uses term definitions, prior/next fields, and its knowledge
    # of how permitting workflows typically operate to infer the order.
    # -------------------------------------------------------------------------
    prompt = f"""
You are an expert in municipal permitting processes and data analysis. You have
been given a list of permit status terms used by a city government. Each term
may include a definition, the department that uses it, and information about
what stage comes before and after it in the permitting process.

Your task is to reconstruct the permitting pipeline: determine the correct
sequence of stages from the beginning of the process (e.g., application
submission or intake) through to the end (e.g., permit issued, approved,
or closed).

Use the following information to determine the sequence:
  1. The "prior" and "next" stage fields, where available
  2. The definitions of each term
  3. Your knowledge of how municipal permitting workflows typically operate

After determining the sequence, identify any terms that are:
  - Parallel stages (can occur at the same time as another stage)
  - Terminal states (end states like "Approved," "Denied," "Withdrawn")
  - Unclear or ambiguous in their position

Return your response as a JSON object with these keys:
  "sequence"    -- an ordered array of stage names, from first to last.
                   For parallel stages, group them as a nested array.
                   Example: ["Intake", ["Plan Review", "Fire Review"], "Inspection"]
  "terminals"   -- an array of terminal state names
  "reasoning"   -- a plain-language explanation of how you determined
                   the sequence (2-4 sentences)
  "ambiguities" -- an array of terms whose position was unclear, with
                   a brief note on why

Return ONLY the JSON object. No explanation, no markdown, no preamble.

Status terms:
{terms_text}
"""

    print("\nAsking AI to reconstruct the permitting pipeline...")
    response = call_llm(
        prompt,
        system_prompt=(
            "You are an expert municipal data analyst. You return only valid "
            "JSON as instructed. You never add preamble or explanation outside "
            "the JSON structure."
        )
    )

    try:
        clean    = re.sub(r"```json|```", "", response).strip()
        pipeline = json.loads(clean)
        print("  Pipeline reconstruction complete.")
        return pipeline
    except json.JSONDecodeError:
        print("  WARNING: Pipeline response could not be parsed as JSON.")
        print("  Saving raw response to 'pipeline_debug.txt'.")
        with open("pipeline_debug.txt", "w") as f:
            f.write(response)
        return {"sequence": [], "terminals": [], "reasoning": response,
                "ambiguities": []}


# =============================================================================
# AI ANALYSIS -- TAXONOMY PROPOSALS
# =============================================================================

def propose_taxonomies(records, pipeline):
    """
    Sends all status terms, definitions, and the reconstructed pipeline
    to the AI and asks it to propose three alternative canonical
    taxonomies. Each taxonomy represents a different design philosophy
    for how the city could organize its status labels.

    Returns a list of three taxonomy dicts.

    NOTE FOR GOVEX ANALYSTS: The three taxonomy "styles" defined in the
    prompt below are deliberately distinct to give staff meaningful
    choices. They are:
      1. Minimal   -- fewest possible stages, maximum simplicity
      2. Balanced  -- moderate granularity, suitable for most cities
      3. Granular  -- preserves departmental nuance, more complex

    If a city's context suggests different styles would be more useful
    (e.g., a city that needs public-facing vs. staff-facing labels),
    update the taxonomy style descriptions in the prompt below.
    """
    terms_text    = format_records_for_prompt(records)
    pipeline_text = json.dumps(pipeline, indent=2)

    # -------------------------------------------------------------------------
    # PROMPT: Taxonomy proposals
    # Purpose: Generate three distinct canonical taxonomies.
    # Each taxonomy has a different design philosophy (minimal, balanced,
    # granular). The AI is asked to return structured JSON that this
    # script can render directly into the Word output.
    #
    # Key design decisions encoded in this prompt:
    #   - Each entry must include legacy term mappings and department info
    #   - Ambiguous terms must be flagged, not silently assigned
    #   - The AI must explain its grouping rationale
    #   - The three taxonomies must be genuinely different, not variations
    #     of the same approach
    # -------------------------------------------------------------------------
    prompt = f"""
You are an expert in municipal permitting processes and data governance. You have
been given a set of permit status terms used across multiple departments in a
city government, along with their definitions and a reconstructed view of the
permitting pipeline sequence.

Your task is to propose THREE alternative canonical taxonomies that this city
could adopt to standardize its permit status terminology. Each taxonomy
represents a different design philosophy:

  TAXONOMY 1 -- MINIMAL
    Use the fewest possible canonical stages. Collapse similar terms
    aggressively. Prioritize simplicity and ease of use for applicants
    and the public. Acceptable to lose some departmental nuance.

  TAXONOMY 2 -- BALANCED
    Use a moderate number of canonical stages. Preserve the most
    meaningful distinctions between stages while eliminating redundant
    or near-duplicate terms. Suitable for both internal staff use and
    public-facing communication.

  TAXONOMY 3 -- GRANULAR
    Preserve departmental nuance. Use more canonical stages to reflect
    the genuine complexity of the permitting process. Better suited for
    internal staff and reporting tools than for public-facing use.

For EACH taxonomy, return a JSON object with:
  "name"        -- the taxonomy name (e.g., "Minimal", "Balanced", "Granular")
  "philosophy"  -- one sentence describing the design approach
  "stages"      -- an ordered array of canonical stage objects, each with:
      "canonical_label"  -- the proposed standard status name
      "definition"       -- a clear, plain-language definition of this stage
      "legacy_terms"     -- array of legacy terms that map to this canonical stage
      "departments"      -- array of departments that used those legacy terms
      "grouping_rationale" -- one sentence explaining why these terms were grouped
      "pipeline_position"  -- where this stage falls in the pipeline
                              (e.g., "Stage 3 of 7", "Parallel with Plan Review")
  "ambiguous_terms" -- array of terms that could not be confidently assigned,
                       each with:
      "term"   -- the ambiguous term
      "reason" -- why it is ambiguous and what clarification is needed

Return a JSON array containing all three taxonomy objects.
Return ONLY the JSON array. No explanation, no markdown, no preamble.

Permitting pipeline context:
{pipeline_text}

Status terms with definitions and departments:
{terms_text}
"""

    print("\nAsking AI to propose three canonical taxonomies...")
    print("  (This may take 30-60 seconds depending on the number of terms.)")

    response = call_llm(
        prompt,
        system_prompt=(
            "You are an expert municipal data governance analyst. You propose "
            "canonical data taxonomies that are practical, clear, and grounded "
            "in how city permitting actually works. You return only valid JSON "
            "as instructed, with no preamble or explanation outside the structure."
        )
    )

    try:
        clean      = re.sub(r"```json|```", "", response).strip()
        taxonomies = json.loads(clean)
        print(f"  Received {len(taxonomies)} taxonomy proposals.")
        return taxonomies
    except json.JSONDecodeError:
        print("  WARNING: Taxonomy response could not be parsed as JSON.")
        print("  Saving raw response to 'taxonomy_debug.txt'.")
        with open("taxonomy_debug.txt", "w") as f:
            f.write(response)
        return []


def format_records_for_prompt(records):
    """
    Formats the list of status term records into a clean text block
    suitable for inclusion in an AI prompt.
    """
    lines = []
    for i, r in enumerate(records, 1):
        line = f"{i}. Term: {r.get('term', '(unknown)')}"
        if r.get("definition"):
            line += f"\n   Definition: {r['definition']}"
        if r.get("department"):
            line += f"\n   Department: {r['department']}"
        if r.get("stage"):
            line += f"\n   Stage: {r['stage']}"
        if r.get("prior"):
            line += f"\n   Prior stage: {r['prior']}"
        if r.get("next"):
            line += f"\n   Next stage: {r['next']}"
        lines.append(line)
    return "\n\n".join(lines)


# =============================================================================
# OUTPUT -- HTML PIPELINE VISUALIZATION
# =============================================================================

def write_pipeline_html(pipeline, output_path):
    """
    Generates a clean HTML file visualizing the permitting pipeline
    as a flowchart. Parallel stages are shown side by side. Terminal
    states are visually distinct. Ambiguous terms are listed separately.

    The HTML file has no external dependencies and opens in any browser.
    Colors and layout can be adjusted in the <style> block below.
    """
    sequence    = pipeline.get("sequence", [])
    terminals   = pipeline.get("terminals", [])
    reasoning   = pipeline.get("reasoning", "")
    ambiguities = pipeline.get("ambiguities", [])

    # Build stage boxes HTML
    stage_boxes = []
    for item in sequence:
        if isinstance(item, list):
            # Parallel stages -- render side by side in a flex row
            parallel_html = "".join([
                f'<div class="stage parallel">{s}</div>' for s in item
            ])
            stage_boxes.append(
                f'<div class="parallel-group">{parallel_html}</div>'
            )
        else:
            is_terminal = item in terminals
            cls = "stage terminal" if is_terminal else "stage"
            stage_boxes.append(f'<div class="{cls}">{item}</div>')

        # Add arrow between stages (not after the last one)
        if item != sequence[-1]:
            stage_boxes.append('<div class="arrow">&#8595;</div>')

    stages_html = "\n".join(stage_boxes)

    # Build ambiguities list
    if ambiguities:
        amb_items = "".join([
            f"<li><strong>{a.get('term', '')}</strong> -- "
            f"{a.get('reason', '')}</li>"
            for a in ambiguities
            if isinstance(a, dict)
        ])
        amb_section = f"""
        <div class="ambiguities">
            <h2>Terms requiring clarification</h2>
            <p>The following terms could not be confidently placed in the
            pipeline. Staff should clarify their meaning before finalizing
            the taxonomy.</p>
            <ul>{amb_items}</ul>
        </div>"""
    else:
        amb_section = ""

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Permitting Pipeline Visualization</title>
<style>
  body {{
    font-family: Arial, sans-serif;
    max-width: 800px;
    margin: 40px auto;
    padding: 0 20px;
    color: #1a1a1a;
    background: #f9f9f9;
  }}
  h1 {{
    font-size: 22px;
    font-weight: 600;
    color: #1F4E79;
    border-bottom: 2px solid #1F4E79;
    padding-bottom: 8px;
  }}
  h2 {{
    font-size: 16px;
    font-weight: 600;
    color: #1F4E79;
    margin-top: 32px;
  }}
  .reasoning {{
    background: #EBF3FA;
    border-left: 4px solid #1F4E79;
    padding: 12px 16px;
    border-radius: 0 6px 6px 0;
    font-size: 14px;
    line-height: 1.6;
    margin: 16px 0 32px;
  }}
  .pipeline {{
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 0;
  }}
  .stage {{
    background: #1F4E79;
    color: #ffffff;
    padding: 12px 28px;
    border-radius: 6px;
    font-size: 15px;
    font-weight: 500;
    min-width: 220px;
    text-align: center;
  }}
  .stage.terminal {{
    background: #2E7D32;
  }}
  .parallel-group {{
    display: flex;
    flex-direction: row;
    gap: 12px;
    justify-content: center;
  }}
  .stage.parallel {{
    background: #5B7FA6;
    min-width: 160px;
  }}
  .arrow {{
    font-size: 22px;
    color: #888;
    line-height: 1.2;
    text-align: center;
  }}
  .ambiguities {{
    background: #FFF8E1;
    border: 1px solid #FFD54F;
    border-radius: 6px;
    padding: 16px 20px;
    margin-top: 32px;
  }}
  .ambiguities ul {{
    margin: 8px 0 0;
    padding-left: 20px;
    font-size: 14px;
    line-height: 1.8;
  }}
  .legend {{
    display: flex;
    gap: 20px;
    margin: 24px 0;
    font-size: 13px;
    align-items: center;
  }}
  .legend-item {{
    display: flex;
    align-items: center;
    gap: 6px;
  }}
  .legend-swatch {{
    width: 16px;
    height: 16px;
    border-radius: 3px;
  }}
  .footer {{
    margin-top: 48px;
    font-size: 12px;
    color: #888;
    border-top: 1px solid #ddd;
    padding-top: 12px;
  }}
</style>
</head>
<body>
<h1>Permitting Pipeline Visualization</h1>
<p>Generated by GovEx Permit Taxonomy Normalizer. This diagram shows the
reconstructed sequence of permit stages based on the status terms provided.
Review this sequence with staff before finalizing any taxonomy proposal.</p>

<h2>How the sequence was determined</h2>
<div class="reasoning">{reasoning}</div>

<div class="legend">
  <div class="legend-item">
    <div class="legend-swatch" style="background:#1F4E79"></div>
    Standard stage
  </div>
  <div class="legend-item">
    <div class="legend-swatch" style="background:#5B7FA6"></div>
    Parallel stage
  </div>
  <div class="legend-item">
    <div class="legend-swatch" style="background:#2E7D32"></div>
    Terminal state
  </div>
</div>

<h2>Pipeline sequence</h2>
<div class="pipeline">
{stages_html}
</div>

{amb_section}

<div class="footer">
  GovEx Permit Taxonomy Normalizer &mdash;
  This visualization is AI-generated and intended for staff review only.
  Pipeline sequence should be verified with department representatives
  before being used as the basis for a canonical taxonomy.
</div>
</body>
</html>"""

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"  Pipeline visualization saved: {output_path}")


# =============================================================================
# OUTPUT -- WORD DOCUMENT
# =============================================================================

def write_word_output(taxonomies, output_path):
    """
    Generates a Word document containing three proposed canonical
    taxonomies, each formatted as a distinct section with:
      - Taxonomy name and philosophy
      - Ordered list of canonical stages with definitions, legacy term
        mappings, department information, and grouping rationale
      - A list of ambiguous terms requiring staff clarification
      - A legacy-to-canonical mapping appendix

    NOTE FOR GOVEX ANALYSTS: Fonts, colors, and heading styles can be
    adjusted in the helper functions below. The document is generated
    using python-docx, which supports most common Word formatting.
    """
    doc = Document()

    # --- Document title and introduction ---
    set_doc_margins(doc)
    add_title(doc, "Permit Status Taxonomy Proposals")
    add_paragraph(doc, (
        "This document presents three proposed canonical taxonomies for "
        "standardizing permit status terminology across city departments. "
        "Each taxonomy reflects a different design philosophy, from minimal "
        "simplicity to granular departmental detail. Staff should review all "
        "three proposals, discuss them with department representatives, and "
        "ratify one before any system changes are made."
    ))
    add_paragraph(doc, (
        "The pipeline visualization accompanying this document (see "
        "pipeline_visualization.html) shows the reconstructed sequence of "
        "permit stages and should be reviewed alongside these proposals."
    ))

    # --- One section per taxonomy ---
    for i, taxonomy in enumerate(taxonomies, 1):
        name      = taxonomy.get("name", f"Taxonomy {i}")
        philosopy = taxonomy.get("philosophy", "")
        stages    = taxonomy.get("stages", [])
        ambiguous = taxonomy.get("ambiguous_terms", [])

        doc.add_page_break()
        add_heading1(doc, f"Proposal {i}: {name}")
        add_paragraph(doc, philosopy, italic=True)

        # Canonical stages
        add_heading2(doc, "Canonical stages")
        for j, stage in enumerate(stages, 1):
            label       = stage.get("canonical_label", "")
            definition  = stage.get("definition", "")
            legacy      = stage.get("legacy_terms", [])
            depts       = stage.get("departments", [])
            rationale   = stage.get("grouping_rationale", "")
            position    = stage.get("pipeline_position", "")

            add_heading3(doc, f"{j}. {label}")
            if position:
                add_paragraph(doc, f"Pipeline position: {position}",
                              color="888888")
            add_paragraph(doc, definition)

            if legacy:
                add_label_value(doc, "Legacy terms mapped here",
                                ", ".join(legacy))
            if depts:
                add_label_value(doc, "Departments",
                                ", ".join(sorted(set(depts))))
            if rationale:
                add_label_value(doc, "Grouping rationale", rationale)

        # Ambiguous terms
        if ambiguous:
            add_heading2(doc, "Terms requiring staff clarification")
            add_paragraph(doc, (
                "The following terms could not be confidently assigned to a "
                "canonical stage. Staff should clarify their meaning with the "
                "relevant department before this taxonomy is finalized."
            ))
            for amb in ambiguous:
                if isinstance(amb, dict):
                    term   = amb.get("term", "")
                    reason = amb.get("reason", "")
                    add_label_value(doc, term, reason)

        # Legacy-to-canonical mapping appendix
        add_heading2(doc, "Appendix: Legacy term mapping")
        add_paragraph(doc, (
            "The table below maps every legacy status term to its proposed "
            "canonical equivalent under this taxonomy. This mapping can be "
            "used as the basis for a data migration once a taxonomy is ratified."
        ))
        add_mapping_table(doc, stages, ambiguous)

    # --- Save ---
    doc.save(output_path)
    print(f"  Taxonomy proposals saved: {output_path}")


# --- Word document helper functions ---

def set_doc_margins(doc):
    """Sets 1-inch margins on all sides."""
    for section in doc.sections:
        section.top_margin    = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin   = Inches(1)
        section.right_margin  = Inches(1)


def add_title(doc, text):
    p          = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run        = p.add_run(text)
    run.bold   = True
    run.font.size  = Pt(18)
    run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)


def add_heading1(doc, text):
    p          = doc.add_paragraph()
    run        = p.add_run(text)
    run.bold   = True
    run.font.size  = Pt(14)
    run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after  = Pt(4)


def add_heading2(doc, text):
    p          = doc.add_paragraph()
    run        = p.add_run(text)
    run.bold   = True
    run.font.size  = Pt(12)
    run.font.color.rgb = RGBColor(0x2E, 0x74, 0xB5)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(2)


def add_heading3(doc, text):
    p          = doc.add_paragraph()
    run        = p.add_run(text)
    run.bold   = True
    run.font.size  = Pt(11)
    run.font.color.rgb = RGBColor(0x1a, 0x1a, 0x1a)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(2)


def add_paragraph(doc, text, italic=False, color=None):
    p   = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size   = Pt(11)
    run.italic      = italic
    if color:
        r, g, b = int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16)
        run.font.color.rgb = RGBColor(r, g, b)
    p.paragraph_format.space_after = Pt(4)


def add_label_value(doc, label, value):
    p    = doc.add_paragraph()
    run1 = p.add_run(f"{label}: ")
    run1.bold      = True
    run1.font.size = Pt(11)
    run2 = p.add_run(value)
    run2.font.size = Pt(11)
    p.paragraph_format.space_after = Pt(2)


def add_mapping_table(doc, stages, ambiguous):
    """
    Adds a two-column table mapping legacy terms to canonical labels.
    Ambiguous terms are included at the bottom with a note.
    """
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"

    # Header row
    hdr_cells        = table.rows[0].cells
    hdr_cells[0].text = "Legacy term"
    hdr_cells[1].text = "Canonical label (proposed)"
    for cell in hdr_cells:
        run = cell.paragraphs[0].runs[0]
        run.bold           = True
        run.font.size      = Pt(10)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        set_cell_background(cell, "1F4E79")

    # Data rows
    for stage in stages:
        canonical = stage.get("canonical_label", "")
        for legacy in stage.get("legacy_terms", []):
            row_cells        = table.add_row().cells
            row_cells[0].text = legacy
            row_cells[1].text = canonical
            for cell in row_cells:
                cell.paragraphs[0].runs[0].font.size = Pt(10)

    # Ambiguous terms at bottom
    for amb in ambiguous:
        if isinstance(amb, dict):
            row_cells        = table.add_row().cells
            row_cells[0].text = amb.get("term", "")
            row_cells[1].text = "-- Requires staff clarification --"
            for cell in row_cells:
                run            = cell.paragraphs[0].runs[0]
                run.font.size  = Pt(10)
                run.italic     = True
                run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)


def set_cell_background(cell, hex_color):
    """Sets the background fill color of a table cell."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color)
    tcPr.append(shd)


# =============================================================================
# ENTRY POINT
# =============================================================================

def main():
    print("\n" + "="*60)
    print("GovEx Permit Taxonomy Normalizer")
    print("="*60)

    # Validate API configuration
    if LLM_PROVIDER == "anthropic" and not ANTHROPIC_API_KEY:
        print("\nERROR: ANTHROPIC_API_KEY is not set.")
        print("Please add your API key to the CONFIGURATION section.")
        sys.exit(1)
    if LLM_PROVIDER == "openai" and not OPENAI_API_KEY:
        print("\nERROR: OPENAI_API_KEY is not set.")
        print("Please add your API key to the CONFIGURATION section.")
        sys.exit(1)

    # Get input file
    file_path = input("\nEnter the path to your input file (Excel or Word): ").strip()
    if not os.path.exists(file_path):
        print(f"Error: File not found -- {file_path}")
        sys.exit(1)

    # Load and parse input
    records = load_input_file(file_path)
    if not records:
        print("\nNo status terms could be loaded. Please check your input file.")
        sys.exit(1)

    print(f"\n  {len(records)} status terms loaded successfully.")
    print("\n" + "="*60)
    print("Ready to analyze. Here is what will happen:")
    print(f"  1. Reconstruct the permitting pipeline using {LLM_PROVIDER.title()} AI")
    print(f"  2. Propose three canonical taxonomies using {LLM_PROVIDER.title()} AI")
    print(f"  3. Generate HTML pipeline visualization")
    print(f"  4. Generate Word document with taxonomy proposals")
    print("="*60)

    confirm = input("\nProceed? (y/n): ").strip().lower()
    if confirm != "y":
        print("Cancelled.")
        sys.exit(0)

    # Determine output directory
    input_dir   = os.path.dirname(os.path.abspath(file_path))
    html_path   = os.path.join(input_dir, OUTPUT_HTML)
    docx_path   = os.path.join(input_dir, OUTPUT_DOCX)

    # Step 1: Reconstruct pipeline
    pipeline = reconstruct_pipeline(records)

    # Step 2: Propose taxonomies
    taxonomies = propose_taxonomies(records, pipeline)

    if not taxonomies:
        print("\nNo taxonomy proposals were returned. Check taxonomy_debug.txt.")
        sys.exit(1)

    # Step 3: Write HTML visualization
    print("\nGenerating outputs...")
    write_pipeline_html(pipeline, html_path)

    # Step 4: Write Word document
    write_word_output(taxonomies, docx_path)

    print("\nDone.")
    print(f"  Status terms analyzed : {len(records)}")
    print(f"  Pipeline stages found : {len(pipeline.get('sequence', []))}")
    print(f"  Taxonomy proposals    : {len(taxonomies)}")
    print(f"\n  HTML visualization    : {html_path}")
    print(f"  Word proposals        : {docx_path}")


if __name__ == "__main__":
    main()
