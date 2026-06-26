# eAtlas Skills

A collection of utility **skills** for managing the [eAtlas](https://eatlas.org.au)
and related NESP / NERP data management work. Each skill is a self-contained
agent workflow (a `SKILL.md` plus any supporting scripts) that an AI coding
agent such as GitHub Copilot in VS Code can follow.

Repository: <https://github.com/eatlas/eatlas-skills>

## Available skills

| Skill | Folder | What it does |
|-------|--------|--------------|
| **pid-author-xml** | [`skills/pid-author-xml`](skills/pid-author-xml) | Converts the free-form author list from an eAtlas dataset report form into an ISO 19115-3 `cit:citedResponsibleParty` XML fragment, looking up ORCIDs (people) and RORs (institutions) from the eAtlas projects database and falling back to the ORCID/ROR public APIs. |

### pid-author-xml

Filling out ISO 19115-3 dataset records with all the required persistent
identifiers is time consuming and error prone. It can take as much as half a day
to determine all the identifiers and fill in the people for a dataset with many
authors. A dataset with 10 authors requires over 900 lines of XML.

This skill takes the free-form text from the eAtlas dataset report form and
cross-references the names and institutions against a local cache of known-good
PIDs and an **optional** `eAtlas_Projects-Database_NERP-NESP.xlsx` database.
Anyone not found is checked against the ORCID and ROR APIs, and confirmed PIDs
can be written back to the local cache so future runs avoid the API call. The
skill uses an agent plus two Python CLIs — one to look up PIDs and one to
convert the gathered information into XML that can be pasted into GeoNetwork. It
is a basic agent designed to run in VS Code, and works with or without the
eAtlas database.

## Installing skills

Skills are installed by copying a skill folder into your agent's skills
directory. For GitHub Copilot in VS Code this is:

- Windows: `%USERPROFILE%\.copilot\skills\`
- macOS / Linux: `~/.copilot/skills/`

### Install with an agent

In an agent chat (e.g. Copilot in VS Code), point it at this repository and ask
it to install a skill. For example:

> Install the **pid-author-xml** skill from
> <https://github.com/eatlas/eatlas-skills> into my Copilot skills folder.

or, to install everything:

> Install **all** skills from <https://github.com/eatlas/eatlas-skills>.

The agent should:

1. Clone (or download) the repository.
2. Copy the chosen skill folder(s) from `skills/` into the skills directory
   above (one subfolder per skill, keeping the `SKILL.md` at its root).
3. Complete any per-skill setup listed in that skill's `SKILL.md` and in the
   "Per-skill setup" section below (for example, creating the conda environment
   and configuring local paths).

### Install manually

```bash
git clone https://github.com/eatlas/eatlas-skills.git
# Copy the skill(s) you want, e.g. on Windows (PowerShell):
Copy-Item -Recurse eatlas-skills\skills\pid-author-xml "$env:USERPROFILE\.copilot\skills\pid-author-xml"
```

Then follow the per-skill setup below.

## Per-skill setup

### pid-author-xml

1. **Python.** Without an Excel database (cache + APIs only — the common case)
   the scripts are stdlib-only, so a generic **Python 3.8+** is enough and no
   conda environment is needed. Only the optional Excel database (step 2) needs
   `openpyxl`; if you use it, create the dedicated environment once:

   ```bash
   cd skills/pid-author-xml
   conda env create -f environment.yml      # creates the "pid-helper" env
   ```

   Then run the scripts with `conda run -n pid-helper python ...`; otherwise just
   use `python ...`.

2. **Configure the database path (optional).** The skill works without a
   database — using its own local cache (`cache/`, built up over time from
   confirmed API lookups) plus the ORCID/ROR APIs. If you have the eAtlas
   projects workbook, point at it to use it as a known-good PID cache and cut
   API calls:

   ```bash
   cp config.example.json config.json
   ```

   ```json
   {
     "db_path": "C:\\path\\to\\eAtlas_Projects-Database_NERP-NESP.xlsx"
   }
   ```

   Leave `db_path` empty (or omit `config.json`) to run database-free.
   `config.json` and `cache/` are git-ignored because they are
   machine-specific. Alternatively, set the `PID_HELPER_DB` environment variable
   or pass `--db`.

See [`skills/pid-author-xml/SKILL.md`](skills/pid-author-xml/SKILL.md) for the
full workflow.

## Repository layout

```
skills/
  <skill-name>/
    SKILL.md              # the agent workflow
    environment.yml       # Python environment (if the skill needs one)
    config.example.json   # template for per-install config (if needed)
    scripts/              # supporting CLIs
    reference/            # reference material used by the skill
```

## Contributing a new skill

1. Create a new folder under `skills/` named after the skill.
2. Add a `SKILL.md` with YAML frontmatter (`name`, `description`) describing
   when the skill applies and the steps to follow.
3. Keep the skill self-contained: include any scripts, `environment.yml`, and
   reference material it needs inside its folder.
4. Put machine-specific values in a git-ignored `config.json` with a committed
   `config.example.json` template.
5. Add the skill to the table and the setup notes in this README.

## Licence

See [LICENSE](LICENSE) if present; otherwise contact the eAtlas team.
