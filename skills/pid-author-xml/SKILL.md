---
name: pid-author-xml
description: >-
  Convert a pasted list of dataset authors (free-form text from a Word
  document) into an ISO 19115-3 cit:citedResponsibleParty XML fragment for a
  NESP MaC dataset metadata record. Looks up ORCIDs (people) and RORs
  (institutions) from the eAtlas projects Excel database, falling back to the
  ORCID and ROR public APIs, and renders the XML per the NESP MaC community
  guide (Appendix B). Use when the user wants to generate the "cited
  responsible parties" / author citation block for a dataset record from a list
  of names and affiliations.
---

# PID author XML for ISO 19115-3 dataset records

Generate the `cit:citedResponsibleParty` XML for the authors of a **dataset**
metadata record. People are matched to ORCIDs and institutions to RORs from a
local cache of known-good PIDs and an optional eAtlas projects database, with
the ORCID/ROR APIs as a fallback.

Deterministic work (reading sources, fuzzy matching, API calls, cache writes,
XML rendering) is done by the Python scripts. Interpreting the pasted author
text, reconciling ambiguous matches, confirming API results, and deciding roles
is done by the agent.

## Sources (in order)

1. **Local CSV cache** (`cache/people.csv`, `cache/institutions.csv`) — the
   skill's own growing set of confirmed PIDs. Searched first; no network.
2. **eAtlas projects database** (optional Excel workbook) — a larger set of
   known-good PIDs. Used if a path is configured.
3. **ORCID and ROR public APIs** — fallback when a record is not in 1 or 2.

The database is **optional**. With no database configured the skill works using
the local cache plus the APIs. After the agent confirms a PID from the APIs, it
should write it back to the local cache (see step 5) so future runs avoid the
API call.

## Reference

- Encoding rules and the canonical XML come from `reference/community-guide.md`
  (Sections 4.2.2 ROR, 4.2.3 ORCID, 5.4 People and organisations, 6.1
  ROR/sub-organisations; Appendix B).
- Optional eAtlas database (the projects workbook, read directly each run so it
  is always current). Its path is **per-install** and resolved from, in
  priority order: the `--db` argument, the `PID_HELPER_DB` environment variable,
  or the `db_path` key in `config.json` at the skill root. Leave it unset to run
  without a database. Sheets used: `People` (columns `Name`, `FirstName`,
  `LastName`, `ORCID`, `Email`, `Institute`) and `Institutions`
  (`InstitutionID`, `Name`, `RORName`, `ROR`). The local cache CSVs use the same
  columns.
## Files and paths

This skill is normally installed in a **global** skills folder, separate from
the user's project workspace. To avoid "write outside the workspace" warnings:

- **Scripts, `config.json`, and `cache/`** live in the **skill directory** (the
  folder containing this `SKILL.md`). The scripts find `config.json` and
  `cache/` automatically via their own location, so the working directory does
  not matter. Refer to the scripts by their full path in the skill directory,
  shown below as `<skill-dir>`.
- **Temporary files** (the JSON inputs you create for the scripts, and any
  saved XML output) must go in a **`scratch/` folder inside the current
  workspace**. Create `scratch/` if it does not exist and write the temp files
  there (e.g. `scratch/pid_authors.json`). These files are disposable.

## Environment

Which Python to use depends on whether the Excel database is configured. In the
commands below, `<python>` means:

- **No Excel database** (cache + APIs only — the common case): a generic
  **Python 3.8+** is enough, because the scripts are stdlib-only on this path.
  Use `python` (or `python3`). No conda environment is needed.
- **Excel database configured** (`config.json` `db_path` is set): reading the
  workbook needs `openpyxl`. Use a Python that has it — create the dedicated
  conda environment once and use `conda run -n pid-helper python`:

  ```bash
  conda env create -f "<skill-dir>/environment.yml"
  ```

So `<python>` is either `python` or `conda run -n pid-helper python`. (If a
database is configured but the interpreter lacks `openpyxl`, the scripts do not
crash — they warn and fall back to the cache and APIs.)

Examples:

```bash
<python> "<skill-dir>/scripts/pid_lookup.py" ...
<python> "<skill-dir>/scripts/generate_xml.py" ...
```

Note: `conda run` cannot accept a multi-line `python -c` script. Always run the
`.py` files, and pass JSON via `--in <file>` (write a temp file under
`scratch/`) rather than a multi-line stdin string.

## Workflow

### 1. Parse the pasted author text (agent)

The user pastes free-form author blocks (name, ORCID, department/school,
institution, city/country, email, and sometimes role notes like
"(principal investigator and point of contact)"). Build one author object per
person:

- `first`, `last`: split the name. **Drop middle names/initials and titles**
  (Dr, Prof, etc.). Example: "Tara R Clark" -> first `Tara`, last `Clark`.
- `institution`: the **top-level organisation** line (e.g. "University of
  Wollongong", "The University of Queensland"). Do **not** include the
  school/department here.
- `given_orcid`: an ORCID if one appears in the text (used to cross-check the
  database), otherwise omit.
- Keep aside (used later in step 4): department/school lines, city, state,
  country, email, and any role note.

### 2. Decide roles (agent)

- If the text explicitly marks a principal investigator, follow it. The dataset
  PI may differ from the project lead, so the author text always wins.
- Otherwise the **first listed** person is the `principalInvestigator`.
- All other contributors are `collaborator`.
- The PI is the point of contact unless the text says otherwise.

### 3. Look up ORCIDs and RORs (Python)

Write the parsed authors to `scratch/pid_authors.json` in the workspace and
resolve:

```json
{
  "authors": [
    {"id": 1, "first": "Tara", "last": "Clark",
     "institution": "University of Wollongong",
     "given_orcid": "https://orcid.org/0000-0002-9648-0867"}
  ]
}
```

```bash
<python> "<skill-dir>/scripts/pid_lookup.py" resolve --in scratch/pid_authors.json
```

The script returns a `sources` block (showing whether the eAtlas database was
loaded and how many local-cache entries were used) and, per author, a `person`
and `institution` result with a `status` (`matched`, `ambiguous`, `not_found`,
`missing`), ranked `candidates` (each tagged with its `source`:
`local-cache`, `eatlas-db`, or — under `api` — the API), the selected ORCID/ROR
when confident, any `orcid_conflict`, and `flags`. When the cache/database
misses, it adds an `api` block with ORCID/ROR API candidates. Use `--no-api` to
skip network calls.

### 4. Reconcile and build the render spec (agent)

For each author decide the final values, then build the `generate_xml.py` spec:

- **Person / ORCID**
  - `matched` -> use `selected_orcid`.
  - `ambiguous` -> inspect `candidates`; disambiguate using the institution. If
    still unclear, leave the ORCID blank and flag for manual review. Do not
    guess.
  - `not_found` -> check the `api` candidates (the API returns institution
    names — use them to pick the right person). If confident, use it and plan to
    **add it to the local cache** (step 5). Otherwise leave blank and flag.
  - If `orcid_conflict` is present, flag the difference; do not silently
    override.
  - Only populate `orcid` when there is a real ORCID. Otherwise omit it.
- **Institution / ROR**
  - `matched` -> set `org_name` to the canonical **`selected_ror_name`** (the
    organisation name in the record must exactly match the ROR record, per
    guide §6.1.2) and `ror` to `selected_ror`.
  - If the institution has no ROR, set `org_name` to the institution text and
    omit `ror`.
  - `not_found` -> check ROR `api` candidates; if confident use it and plan to
    **add it to the local cache** (step 5), otherwise keep the text and flag.
  - **Sub-organisations** (school, faculty, centre, department, e.g.
    "TropWATER", "Radiogenic Isotope Facility"): use the **parent** ROR and
    parent ROR name as `org_name`, and put the sub-unit name in
    `delivery_point` (guide §6.1.2).
- **Address**: put department/school/sub-unit lines in `delivery_point`. Add
  `city`, `administrative_area` (state, long form), and `country` only where
  the text provides them.
- **Email**: include `email` **only for the principal investigator** (and the
  point of contact). Omit for all other contributors.
- **Name**: `individual_name` is `Family, Given` with no title
  (e.g. `Clark, Tara`).
- Mark the point of contact with `"point_of_contact": true`.

Render spec example:

```json
{
  "authors": [
    {
      "role": "principalInvestigator",
      "individual_name": "Clark, Tara",
      "orcid": "https://orcid.org/0000-0002-9648-0867",
      "email": "tara_clark@uow.edu.au",
      "org_name": "University of Wollongong",
      "ror": "https://ror.org/00jtmb277",
      "delivery_point": "School of Science",
      "city": "Wollongong",
      "country": "Australia",
      "point_of_contact": true
    },
    {
      "role": "collaborator",
      "individual_name": "Leonard, Nicole",
      "orcid": "https://orcid.org/0000-0003-2578-7738",
      "org_name": "The University of Queensland",
      "ror": "https://ror.org/00rqy9422",
      "delivery_point": "Radiogenic Isotope Facility, School of the Environment",
      "city": "Brisbane",
      "country": "Australia"
    }
  ]
}
```

Notes on the spec:
- Omit any field that does not apply (e.g. no `orcid`, no `ror`, no `email`).
- A person with no organisation can omit `org_name`/`ror`; the individual is
  then recorded directly under `cit:party` (guide §5.4).

### 5. Remember confirmed PIDs in the local cache (Python)

For each person or institution you resolved from the **APIs** (not already in
the cache or database) and are confident about, append it to the local cache so
future runs skip the API call. The cache uses `Family, Given` names and the same
fields as the database.

```bash
<python> "<skill-dir>/scripts/pid_lookup.py" cache-add-person --first Malcolm --last McCulloch --orcid https://orcid.org/0000-0003-1538-1558 --institute UWA
<python> "<skill-dir>/scripts/pid_lookup.py" cache-add-institution --institution-id UWA --name "University of Western Australia" --ror-name "The University of Western Australia" --ror https://ror.org/047272k79
```

Entries are de-duplicated by ORCID/ROR (or name). Only add entries you have
sanity-checked. If a full eAtlas database is configured, also note these in the
report (step 7) as candidates to add to that database.

### 6. Generate the XML (Python)

Write the resolved spec to `scratch/pid_spec.json` in the workspace, then:

```bash
<python> "<skill-dir>/scripts/generate_xml.py" --in scratch/pid_spec.json
```

This prints the `cit:citedResponsibleParty` blocks (to paste into
`mri:citation / cit:CI_Citation`). If any author has `point_of_contact: true`,
it also prints a matching `mri:pointOfContact` block (to paste into
`mri:MD_DataIdentification`). The fragment is namespace-free — paste it into the
full record, which already declares the namespaces.

### 7. Report (agent, in chat)

After presenting the XML, give a short report covering:
- Which sources were used (local cache, eAtlas database, APIs) from the
  `sources` block.
- People not found / ORCID missing (left blank in the XML).
- Institutions not found / ROR missing (org name kept, no ROR).
- ORCID conflicts between the author text and the cache/database.
- Ambiguous matches that need manual confirmation.
- New PIDs added to the local cache, and any that should also be added to the
  eAtlas database (if one is configured).

Do not edit the eAtlas Excel database; only recommend additions. The local CSV
cache may be written via the cache-add commands.

## Scope

- Dataset records only.
- Generates the author citation (`cit:citedResponsibleParty`) and the
  point-of-contact block. It does not generate the rest of the record.
- The eAtlas database is optional; the skill also works with only the local
  cache and the public APIs.
