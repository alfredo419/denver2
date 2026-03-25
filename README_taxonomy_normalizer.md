# GovEx Permit Taxonomy Normalizer

**Script:** `permit_taxonomy_normalizer.py`
**Purpose:** Reads a city's permit status terms and their definitions,
uses an AI language model to reconstruct the permitting pipeline and
analyze the terms, and produces three alternative canonical taxonomy
proposals for staff review — along with a visual pipeline diagram.

This script is part of GovEx's Permitting Data Quality toolkit, developed
in connection with work on Denver's permitting transparency initiative. It
is designed to be generalizable to any city's permitting system.

---

## Who this is for

**City technicians** can run this script with minimal setup, provided
an AI API key has been configured (see Setup below). The script is
interactive and walks you through every decision before processing begins.

**GovEx analysts** reviewing or adapting this script should pay particular
attention to the AI prompts, which are the analytical core of the tool.
Each prompt is clearly marked and commented in the code. Adjusting the
prompts is the primary lever for improving output quality for a specific
city's context.

---

## What the script does, step by step

1. **Opens your input file and detects the format.**
   The script accepts either an Excel (.xlsx) or Word (.docx) file. It
   detects the format automatically from the file extension.

2. **For Excel files: selects the right sheet and handles merged cells.**
   If the file has multiple sheets, the script lists them and asks you
   to choose. If merged cells are detected, the script explains the
   problem and asks permission to fix them before reading the data.

3. **For Word files: looks for a table first, then falls back to AI parsing.**
   If the document contains a table of status terms, the script reads it
   directly. If there is no table — for example, if the terms are listed
   in prose — the script sends the document text to the AI and asks it
   to extract the terms. This fallback works well for clean documents but
   is sensitive to inconsistent formatting.

4. **Maps your column or field names to the fields the script needs.**
   The script offers auto-detection or manual mapping, and asks you to
   confirm before proceeding. This works the same way whether the input
   is Excel or Word.

5. **Sends the terms to the AI to reconstruct the permitting pipeline.**
   The AI reads every term, its definition, and any prior/next stage
   information provided, and determines the likely sequence of stages
   in the permitting process — from intake through to approval or
   closure. Parallel stages (stages that can happen simultaneously) and
   terminal states (end states like "Approved" or "Withdrawn") are
   identified separately.

6. **Sends the terms and pipeline to the AI to propose three taxonomies.**
   The AI proposes three alternative ways the city could standardize its
   status terminology, each reflecting a different design philosophy:
   - **Minimal** — fewest possible stages, maximum simplicity, best for
     public-facing use
   - **Balanced** — moderate granularity, suitable for both staff and
     applicants
   - **Granular** — preserves departmental nuance, best for internal
     reporting and staff use

   For each taxonomy, the AI provides canonical labels, definitions,
   mappings from legacy terms, department attribution, and flags any
   terms it could not confidently classify.

7. **Generates an HTML pipeline visualization.**
   A standalone HTML file showing the reconstructed pipeline as a
   flowchart. Opens in any web browser. Parallel stages are shown side
   by side; terminal states are color-coded. Ambiguous terms are listed
   separately with an explanation of why they could not be placed.

8. **Generates a Word document with the three taxonomy proposals.**
   Each proposal is formatted as a distinct section containing the
   canonical stages, definitions, legacy term mappings, department
   attribution, ambiguous terms, and a full legacy-to-canonical mapping
   table as an appendix.

---

## Ideal data format

The script works best when the input file is structured as follows:

### Excel input

- **File format:** Excel (.xlsx), one sheet per dataset
- **Structure:** One row per status term, header row in row 1
- **No merged cells** in the data area
- **No blank rows** between records

The script looks for these fields. Column names do not need to match
exactly — the mapping step handles variations:

| Field | What it contains | Required? |
|---|---|---|
| Term | The status label as it appears in the system | Required |
| Definition | A description of what the status means | Strongly recommended |
| Department | The department that uses this term | Strongly recommended |
| Stage | A stage number or name indicating where this falls in the process | Optional but valuable |
| Prior stage | The name of the stage that comes before this one | Optional but valuable |
| Next stage | The name of the stage that comes after this one | Optional but valuable |

**The more context you provide, the better the AI's analysis will be.**
A list of bare status labels with no definitions will produce generic
taxonomy proposals. A list of terms with definitions, department
attribution, and pipeline position information will produce proposals
that are specific, accurate, and actionable.

### Word input

If the city provides a Word document, the script expects either:

- **A table** with column headers in the first row and one row per
  status term. This is the most reliable format for Word input.
- **A structured list or narrative** describing each term. The script
  will use the AI to extract terms from unstructured text, but this
  is less reliable than a table and may require review.

### Preparing your data before running the script

Before handing data to the script, ask the city to do the following:

- **Collect terms from all departments,** not just one. The value of
  this analysis comes from seeing how different departments name the
  same or similar stages. A partial list produces a partial taxonomy.
- **Include definitions wherever possible.** Even rough, informal
  definitions ("this status means the application has been received
  but not yet assigned to a reviewer") are far more useful than labels
  alone.
- **Note which department uses each term.** If a city has ten departments
  each contributing terms, the department column is what allows the
  output to show which parts of the organization use which language.
- **Include prior/next stage information if available.** If the
  permitting system has any concept of workflow sequence — even
  informally documented — capturing it here significantly improves
  the pipeline reconstruction.

---

## Setup and installation

### Requirements

- Python 3.9 or higher
- An API key for either Anthropic (Claude) or OpenAI (GPT-4o)
- The following Python libraries:

```
pip install -r requirements_taxonomy.txt
```

The `requirements_taxonomy.txt` file contains:

```
pandas>=2.0.0
openpyxl>=3.1.0
python-docx>=1.1.0
requests>=2.31.0
```

### Configuring your API key

Open the script and find the `CONFIGURATION` section near the top.
Set your provider and paste in your API key:

```python
LLM_PROVIDER      = "anthropic"   # or "openai"
ANTHROPIC_API_KEY = "your-key-here"
```

**Security note:** Do not share or commit a file containing a real API
key to a public repository. If this script will be stored on GitHub,
use an environment variable instead:

```python
import os
ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY", "")
```

Then set the environment variable in your terminal before running:

```
export ANTHROPIC_API_KEY=your-key-here   # Mac/Linux
set ANTHROPIC_API_KEY=your-key-here      # Windows
```

### Running the script

```
python permit_taxonomy_normalizer.py
```

---

## Output files

Both output files are saved in the same folder as your input file.

**`pipeline_visualization.html`**
A visual flowchart of the reconstructed permitting pipeline. Open it
in any web browser. Share it with city staff as a conversation starter
before presenting the taxonomy proposals — it helps everyone agree on
the sequence before debating the labels.

**`taxonomy_proposals.docx`**
A Word document containing all three taxonomy proposals. Each proposal
includes a full legacy-to-canonical mapping table as an appendix, which
can be used as the basis for a data migration once staff ratify one of
the proposals.

---

## Configuration

The following settings can be adjusted at the top of the script:

| Setting | Default | What it controls |
|---|---|---|
| `LLM_PROVIDER` | `"anthropic"` | Which AI service to use: `"anthropic"` or `"openai"` |
| `ANTHROPIC_MODEL` | `"claude-sonnet-4-20250514"` | Anthropic model to use |
| `OPENAI_MODEL` | `"gpt-4o"` | OpenAI model to use |
| `OUTPUT_HTML` | `"pipeline_visualization.html"` | Name of the HTML output file |
| `OUTPUT_DOCX` | `"taxonomy_proposals.docx"` | Name of the Word output file |

---

## Notes and disclaimers for GovEx analysts

**The prompts are the most important thing to understand.**
This script uses an AI language model to do its core analytical work.
The quality of the output depends directly on the quality of the prompts.
There are three prompts in the script, each clearly marked with a comment
block:
- `parse_word_text_with_ai()` — extracts terms from unstructured Word text
- `reconstruct_pipeline()` — determines the sequence of permit stages
- `propose_taxonomies()` — generates the three canonical taxonomy proposals

If the output feels generic, inaccurate, or poorly suited to a city's
context, the prompts are the first place to look. Adding city-specific
context (the name of the permitting system, the types of permits involved,
the number of departments) to the system prompt or user prompt will
typically improve results significantly.

**The taxonomy proposals are a starting point, not a final answer.**
The AI does not know how a city actually operates. It reasons from
definitions and domain knowledge, but it cannot know about informal
conventions, political sensitivities between departments, or legacy
system constraints. The proposals must be reviewed and ratified by staff
— particularly representatives from each department that contributed
terms — before any system changes are made.

**The pipeline reconstruction is more reliable with richer input.**
If the input data has no prior/next stage fields and only sparse
definitions, the AI is essentially guessing the sequence from label
names alone. This can produce reasonable results for standard permitting
workflows, but unusual or complex processes will benefit from staff
providing explicit pipeline context. Consider asking the city to annotate
their term list with at least rough pipeline positions before running.

**The Word parsing fallback is the most fragile part of the script.**
When a Word document has no tables, the script sends the raw document
text to the AI for extraction. This works well for clean, consistently
formatted documents. For documents with inconsistent formatting, mixed
content, or terms embedded in paragraphs alongside other information,
the extraction may be incomplete or inaccurate. In these cases, the
most reliable fix is to ask the city to restructure their document as
a table, or to re-submit their data as an Excel file.

**API costs are modest but real.**
This script makes up to four API calls per run — one for Word text
extraction (if needed), one for pipeline reconstruction, and one for
the taxonomy proposals (which is the most token-intensive call). For
a typical dataset of 50–150 status terms, total API cost per run should
be well under $1 USD using either Anthropic or OpenAI pricing as of
early 2026. For very large term lists, costs will be higher.

**JSON parsing failures produce debug files.**
If the AI returns a response that cannot be parsed as JSON — which can
happen if the model adds unexpected preamble or formatting — the script
saves the raw response to a debug file (`pipeline_debug.txt` or
`taxonomy_debug.txt`) and continues. If output is missing or incomplete,
check for these files first. The raw response usually contains the
correct information in an unparseable format, which can be cleaned up
manually or used to improve the prompt.

**This script does not apply the taxonomy to the city's data.**
It produces proposals for staff review. Applying a ratified taxonomy
back to the permitting dataset — replacing legacy labels with canonical
ones across all records — is a separate step that should be done in
coordination with the city's IT team or permitting system vendor.

---

## Questions and contributions

This script was developed by GovEx. For questions about adapting it to
a specific city's context, contact the GovEx analyst assigned to that
engagement.
