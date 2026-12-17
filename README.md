# Species Interaction Extraction from PDFs

## Overview

This project is a Python tool that reads a table or appendix from a scientific paper (PDF) and converts it into species-interaction records in the **general interactions template** (`_general_intxn_TEMPLATE.xlsx`).

The tool runs entirely on a local computer with **no AI model and no API key**. It locates the requested table, reads its rows and columns, interprets each row as one or more interactions between species, checks every record against the template's dropdown lists and the interaction classification table (`interactions.csv`), and writes the result into a copy of the template.

Records the tool is unsure about are kept and explained in the `notes` column so they can be reviewed by hand.

## Key Features

- Finds a named table or appendix (for example `Table 1` or `Appendix S2`), including tables that continue across pages
- Reads tables drawn with ruled lines and tables made only of aligned text
- Reads footnote legends (for example `I, insectivore`) and uses them to decode table columns
- Supports trait/guild tables, focal-species tables, and species-pair tables
- Takes effect values (-1, 0, +1) from `interactions.csv`, never from the paper
- Looks up each species' group and taxonomic rank using GBIF when online, with an offline fallback
- Fills the citation and DOI link automatically when the journal prints them
- Removes duplicate records and adds the supporting table row (with page number) to each record
- Preserves the template's dropdowns, data validation and formulas in the output file

## How It Works

The program runs in five stages:

1. **Load vocabularies:** reads the allowed values from the template's `dropdowns` sheet and the interaction definitions and effects from `interactions.csv`.
2. **Find and read the table:** locates the caption that matches the keyword, extracts the table (ruled or unruled), follows it across pages, rebuilds column headers, and parses footnote legends.
3. **Interpret rows:** splits each species cell into a common and scientific name and turns each row into one or more raw interaction records.
4. **Validate and normalise:** checks taxonomy, snaps values to the dropdown lists, computes effects from `interactions.csv`, fills defaults, and removes duplicates.
5. **Write the template:** copies the template and writes the records into the `entry` sheet.

## Supported Table Types

| Table Type | How It Is Recognised | Result |
|---|---|---|
| Trait / guild table | A species column and a diet or guild column explained in the table notes | Each species is paired with a broad food type (for example insectivore: predation on insects) |
| Focal-species table | `--focal` is given on the command line | The focal species is paired with every species in the table |
| Pair table | Two columns of scientific names | The first column is taxa1 and the second is taxa2 |
| Checklist | Species only, with no diet column and no second species | No records; the tool reports that the table contains no interactions |

### Built-in guild rules

| Guild | Interaction | Partner |
|---|---|---|
| Insectivore | predation | insects (*Insecta*) |
| Frugivore | herbivory-frugivory | fruiting plants |
| Granivore / seedeater | herbivory-granivory | seeds |
| Nectarivore | herbivory-nectivory | flowering plants |
| Folivore | herbivory-folivory | plants (leaves) |
| Piscivore | predation | fish |
| Carnivore | predation | vertebrate prey (group unspecified) |
| Omnivore | skipped (too general) | none |

A code such as `frugivore/granivore` produces two records. Guild-derived records default to `weak` confidence.

## Technologies Used

| Category | Technologies |
|---|---|
| Programming Language | Python 3.9+ |
| PDF Parsing | pdfplumber |
| Spreadsheet Handling | openpyxl |
| Data Handling | pandas |
| Taxonomy Lookup (optional) | GBIF species-match web service |
| Reference Data | `_general_intxn_TEMPLATE.xlsx`, `interactions.csv` |
| AI Assistance | Claude Sonnet 5.5 (Anthropic), used to help develop parts of the program, specifically the function that reads tables without ruled lines (_unruled_table), and to draft this README |

## Installation

```bash
pip install pdfplumber openpyxl pandas
```

If the PDF is a scan, run OCR first (for example `ocrmypdf scan.pdf readable.pdf`). The tool needs a PDF with a real text layer.

## Project Structure
 
```
PDF-Extraction-Perakam/
├── extract_interactions.py          # main program
├── _general_intxn_TEMPLATE.xlsx     # output template with dropdown lists
├── interactions.csv                 # interaction classification and effect values
├── README.md
```
 
Inside `extract_interactions.py` the code is organised in five stages:
 
| Stage | Main functions |
|---|---|
| 1. Load vocabularies | `load_vocab` |
| 2. Find and read the table | `read_tables`, `_table_on_page`, `_unruled_table`, `merge_genus_species`, `parse_legends` |
| 3. Interpret rows | `split_name`, `interpret_guild_table`, `interpret_focal_table`, `interpret_pair_table` |
| 4. Validate and normalise | `gbif_match`, `snap_interaction`, `compute_effects`, `normalise` |
| 5. Write the template | `write_template` |
 
The template and `interactions.csv` are found automatically when they are in the same folder as the script. The files are read fresh on every run, so editing a dropdown list or an effect value needs no code changes.


## Usage
Replace filenames and keywords as needed.
```bash
python extract_interactions.py paper.pdf --keyword "Table 1"
```

With study details copied into every row:

```bash
python extract_interactions.py paper.pdf --keyword "Table 1" \
  --location "Las Cruces Biological Station, Puntarenas" \
  --country "Costa Rica" \
  --year "2005-2014" \
  --time-of-year "January; July-August" \
  --recorder "LHP"
```

For a table about a single species:

```bash
python extract_interactions.py paper.pdf --keyword "Appendix 1" \
  --focal "Northern Saw-whet Owl|Aegolius acadicus|bird" \
  --interaction predation --focal-role taxa1 \
  --partner-group mammal
```

On Windows Command Prompt, type each command on one line and leave out the `\` characters.

## Command-Line Options

| Option | Description |
|---|---|
| `pdf` | PDF to read (default: first PDF next to the script) |
| `--keyword`, `-k` | **Required.** Which table to read, for example `"Table 1"`, `"Appendix S2"` or `"diet"` |
| `--template` | Template workbook (default: first `*TEMPLATE*.xlsx` next to the script) |
| `--interactions` | Interaction table (default: `interactions.csv` next to the script) |
| `--output`, `-o` | Output file (default: `<pdf name>_interactions.xlsx`) |
| `--taxa-group` | Group of the species in the table, for example `bird` (default: guessed from the paper) |
| `--focal` | Focal species as `"Common name\|Scientific name\|group"` |
| `--interaction` | Force the interaction type (must be a name in `interactions.csv`) |
| `--focal-role` | Put the focal species in `taxa1` or `taxa2` |
| `--partner-group` | Default group of partner species in a focal table |
| `--confidence` | `weak`, `strong` or `artificial` (default: `weak` for guild tables) |
| `--location`, `--country`, `--latitude`, `--longitude`, `--elevation` | Study-site details copied into every row |
| `--year`, `--time-of-year`, `--timing-location-excerpt` | Study-timing details copied into every row |
| `--citation`, `--url`, `--recorder` | Override the citation and link, or set the recorder |
| `--no-gbif` | Skip the online GBIF taxonomy check |

Run `python extract_interactions.py --help` to see the full list.

## Choosing the Keyword

- **Table label (recommended):** use the label exactly as printed in the caption. `"Table 1"` matches `Table 1` and `Table 1 (continued)` but not `Table 10`. Matching ignores capital letters and spaces.
- **Free text:** a word such as `"diet"` makes the tool score pages by how often the words appear. This is less precise.

## Choosing the Interaction Type

For focal-species and pair tables the interaction type is chosen from the keyword:

| Keyword contains | Interaction | Focal species is |
|---|---|---|
| nest predat | nest predation | taxa2 |
| predator | predation | taxa2 |
| brood parasit | brood parasitism | taxa1 |
| pollinat | pollination | taxa1 |
| frugivor, fruit | herbivory-frugivory | taxa1 |
| seed dispers | herbivory-endozoochory | taxa1 |
| granivor, seed | herbivory-granivory | taxa1 |
| nectar | herbivory-nectivory | taxa1 |
| folivor, leaf | herbivory-folivory | taxa1 |
| parasite, pathogen | parasitism | taxa2 (host) |
| host | parasitism | taxa1 (parasite) |
| mixed flock | facilitation-mixed flocking | taxa1 |
| compet | competition-food | taxa1 |
| diet, prey, food, forag | predation | taxa1 |

> **Important:** if the keyword matches none of these (for example `"Table 3"`), the tool falls back to **predation** without a warning. For such tables always pass `--interaction`, and check the printed line `[info] focal-species table: '...', focal species is taxaN`.
>
> For two species from the same group (for example bird and bird), the tool cannot tell which species plays which role, so it follows the order of the matching `interactions.csv` row. Use `--focal-role` to put the focal species in the correct column and check the effect signs in the output.

## Output

Records are written to the `entry` sheet of a copy of the template, one per row from row 2.

| Column(s) | Filled from |
|---|---|
| Common and scientific names | The table (or `--focal`) |
| Resolution | GBIF rank, or the shape of the name (`Genus sp.` is genus, two words is species, three words is subspecies, `-idae` is family) |
| Group | GBIF, the table, `--taxa-group` / `--partner-group`, or a guess from the paper |
| `effect_on_tx1`, `effect_on_tx2` | Always `interactions.csv` |
| `interaction` | Interaction rules, matched to the dropdown names |
| `interaction_confidence` | `--confidence`; `weak` for guild tables |
| `interaction_excerpt` | Table label, page number and the row's text |
| `source_citation`, `source_URL` | Found in the PDF, or `--citation` / `--url` |
| Location, country, coordinates, year, season, recorder | Command-line options |
| `entry_date` | Today's date |
| `notes` | Everything the tool is unsure about |

The `version` formula is kept. The template's dependent dropdowns use Google Sheets functions, so open the output in Google Sheets for them to work.

## Validation

| Check | What happens |
|---|---|
| Taxonomy (GBIF) | A good match supplies group and rank; disagreements and fuzzy matches are noted |
| Dropdown values | Group, resolution, confidence, life stage and season are matched to the allowed lists; unmatched values are left blank and noted |
| Interaction name | Matched to the names allowed for that group pair (for example `facilitation-feeding` becomes `facilitation-feeding/foraging`) |
| Effects | Looked up in `interactions.csv` by group pair, in either order; if the pair is missing, effects are copied from other rows only when they all agree, and a note asks you to check |
| Abbreviated genera | `C. aurantiirostris` is expanded if the paper spells out exactly one full name; otherwise it is flagged |
| Duplicates | Records with the same species, interaction, life stages and location are merged |

## Customisation

The rules are in tables near the top of `extract_interactions.py`:

| To change | Edit |
|---|---|
| How diet or guild codes become interactions | `GUILD_RULES` |
| Which keyword means which interaction | `KEYWORD_RULES` |
| Words used to guess a species group | `GROUP_WORDS` |
| Words that mark a table header row | `HEADER_ROW_RE` |
| Allowed values, effects and interaction names | Your template and `interactions.csv` (no code change) |

## Troubleshooting

| Message | What to do |
|---|---|
| `Could not find the PDF / template / interactions.csv` | Put the files in the folder you run from, or pass their paths |
| `No text layer found` | The PDF is a scan; run OCR first |
| `No table matching '...' was found` | Use the exact caption wording, such as `"Table 2"` |
| `... contains no interactions to extract` | The table is a species list; use `--focal` only if every species interacts with one focal species |
| `could not tell which species interact` | The table is probably about one species; add `--focal` |
| `No interaction records found` | A table was found but gave no records; check the printed `[info]` lines |
| `GBIF not reachable` | No internet; the run continues, or add `--no-gbif` |

Always compare the printed line `[info] Table N: pages [...], X rows` with the paper. It is the quickest way to see whether the table was read completely.

## Known Limitations

- The interaction type defaults to predation when the keyword matches no rule (see *Choosing the Interaction Type*)
- Effect direction for two species from the same group depends on the `interactions.csv` row order and on `--focal-role`
- One table is read per run
- A table inside one column of a two-column page layout, with no ruled lines, may be read as a single block of text; the row count in the `[info]` line will then be far too small
- Merged cells, rotated headers and very irregular tables may not be read correctly
- Only rows with a recognisable scientific name (or higher taxon such as a family) are used
- Misspellings in the paper are copied as they are; GBIF often flags them in `notes`
- Study details (location, coordinates, years, season) are not read from the text and must be given as options

## Reviewing the Output

1. Filter the `notes` column and review every row that has a note.
2. Compare the row count with the paper.
3. Spot-check rows against the PDF using `interaction_excerpt`.
4. Check effect signs for same-group pairs.
5. Fill in blank groups, resolutions and prey groups (for example carnivore rows).
6. Confirm the confidence level suits the evidence.
7. Upload to Google Sheets if you rely on the dependent dropdowns.

## Project Status

Working prototype. The tool has been tested on three papers (a trait/guild table, a focal-species appendix and a species checklist). Known issues are listed under Known Limitations.

## About This Project
 
This project was created by Lalitha Hasa Perakam as part of the Spatial and Community Ecology (SpaCE) Lab, Vertically Integrated Projects (VIP) program at Michigan State University (MSU).
