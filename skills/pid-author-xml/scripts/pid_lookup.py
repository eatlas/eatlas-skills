#!/usr/bin/env python3
"""Look up ORCIDs (people) and RORs (institutions) for dataset authors.

Stdlib only (openpyxl is imported lazily, and only when an Excel database is
configured). Deterministic matching is done here; interpretation and final
decisions are left to the agent.

Sources are searched in this order, then the APIs are used as a fallback:
  1. Local CSV cache (cache/people.csv, cache/institutions.csv) - the skill's
     own growing set of known-good PIDs.
  2. The optional eAtlas Excel database (if a path is configured).
  3. The ORCID and ROR public APIs.

The database is OPTIONAL: with no database configured the skill still works
using the local cache plus the APIs. Use the cache-add-* commands to remember
PIDs the agent has confirmed, reducing future API calls.

Subcommands
-----------
resolve                Read a JSON spec of authors from stdin (or --in) and emit
                       an enriched JSON result with matches, API fallbacks and
                       flags.
person                 Look up a single person by --first/--last (debug helper).
institution            Look up a single institution by --name (debug helper).
cache-add-person       Append a confirmed person to the local CSV cache.
cache-add-institution  Append a confirmed institution to the local CSV cache.

JSON input for `resolve`:
{
  "authors": [
    {
      "id": 1,
      "first": "Tara",
      "last": "Clark",
      "institution": "University of Wollongong",   # optional, from author text
      "given_orcid": "https://orcid.org/0000-..."   # optional, from author text
    }
  ]
}
"""
from __future__ import annotations

import argparse
import json
import os
import re
import csv
import sys
import urllib.parse
import urllib.request
from difflib import SequenceMatcher
from pathlib import Path

# openpyxl is imported lazily inside _load_xlsx so the skill can run with the
# stdlib alone (APIs + local CSV cache) when no Excel database is configured.

# The Excel workbook is an OPTIONAL cache of known-good PIDs. Its path is
# per-install, resolved (in priority order) from: the --db argument, the
# PID_HELPER_DB environment variable, or the "db_path" key in config.json at the
# skill root. When none is set the skill still works using the local CSV cache
# and the ORCID/ROR APIs.
SKILL_ROOT = Path(__file__).resolve().parent.parent
CONFIG_PATH = SKILL_ROOT / "config.json"
CACHE_DIR = SKILL_ROOT / "cache"
PEOPLE_CACHE = CACHE_DIR / "people.csv"
INSTITUTIONS_CACHE = CACHE_DIR / "institutions.csv"

PEOPLE_FIELDS = ["name", "first", "last", "orcid", "email", "institute"]
INSTITUTION_FIELDS = ["institution_id", "name", "ror_name", "ror"]


def resolve_db_path(cli_db: str | None) -> str | None:
    """Return the configured Excel cache path, or None if not configured.

    The database is optional, so this never errors on a missing config.
    """
    if cli_db:
        return cli_db
    env = os.environ.get("PID_HELPER_DB")
    if env:
        return env
    if CONFIG_PATH.exists():
        try:
            cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        except json.JSONDecodeError as e:
            raise SystemExit(f"Could not parse {CONFIG_PATH}: {e}")
        if cfg.get("db_path"):
            return cfg["db_path"]
    return None


# Strings that mean "no identifier" in the spreadsheet.
NULL_TOKENS = {"", "not found", "not found.", "unable to determine", "none", "n/a", "tbd"}

PERSON_MATCH = 0.90      # >= this on the best candidate -> confident match
PERSON_AMBIG_DELTA = 0.06  # 2nd candidate within this of best -> ambiguous
PERSON_FLOOR = 0.62      # below this -> treated as not found in cache
INST_MATCH = 0.88
INST_FLOOR = 0.60


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------
def norm(s) -> str:
    if s is None:
        return ""
    return re.sub(r"[^a-z0-9 ]", "", str(s).lower()).strip()


def ratio(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b).ratio()


def clean_id(value, must_contain: str) -> str | None:
    """Return a clean identifier URL, or None for null/placeholder values."""
    if value is None:
        return None
    v = str(value).strip()
    if v.lower() in NULL_TOKENS:
        return None
    if must_contain in v.lower():
        return v
    return None


# --------------------------------------------------------------------------
# Source loading (local CSV cache + optional Excel database)
# --------------------------------------------------------------------------
def _person_from_row(r: dict, source: str) -> dict | None:
    name = r.get("name") or r.get("Name")
    last = r.get("last") or r.get("LastName")
    if not name and not last:
        return None
    return {
        "name": (str(name).strip() if name else ""),
        "first": (str(r.get("first") or r.get("FirstName") or "").strip()),
        "last": (str(last).strip() if last else ""),
        "orcid": clean_id(r.get("orcid") or r.get("ORCID"), "orcid.org"),
        "email": (str(r.get("email") or r.get("Email")).strip()
                  if (r.get("email") or r.get("Email")) else None),
        "institute": (str(r.get("institute") or r.get("Institute")).strip()
                      if (r.get("institute") or r.get("Institute")) else None),
        "source": source,
    }


def _institution_from_row(r: dict, source: str) -> dict | None:
    iid = r.get("institution_id") or r.get("InstitutionID")
    name = r.get("name") or r.get("Name")
    if not iid and not name:
        return None
    return {
        "institution_id": (str(iid).strip() if iid else ""),
        "name": (str(name).strip() if name else ""),
        "ror_name": (str(r.get("ror_name") or r.get("RORName") or "").strip()),
        "ror": clean_id(r.get("ror") or r.get("ROR"), "ror.org"),
        "source": source,
    }


def _load_xlsx(path: str):
    """Read the eAtlas workbook. openpyxl is imported here (lazy)."""
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)

    def rows(sheet):
        ws = wb[sheet]
        it = ws.iter_rows(values_only=True)
        header = [str(h).strip() if h is not None else "" for h in next(it)]
        for r in it:
            yield {header[i]: r[i] for i in range(min(len(header), len(r)))}

    people = [p for p in (_person_from_row(r, "eatlas-db") for r in rows("People")) if p]
    insts = [i for i in (_institution_from_row(r, "eatlas-db") for r in rows("Institutions")) if i]
    wb.close()
    return people, insts


def _load_csv(path: Path, builder, source: str) -> list[dict]:
    if not path.exists():
        return []
    out = []
    with path.open(newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            rec = builder(r, source)
            if rec:
                out.append(rec)
    return out


def load_sources(db_path: str | None):
    """Load people/institutions from the local CSV cache and the optional
    Excel database. Returns (people, institutions, meta)."""
    people = _load_csv(PEOPLE_CACHE, _person_from_row, "local-cache")
    insts = _load_csv(INSTITUTIONS_CACHE, _institution_from_row, "local-cache")
    meta = {
        "local_cache_people": len(people),
        "local_cache_institutions": len(insts),
        "eatlas_db": False,
        "eatlas_db_people": 0,
        "eatlas_db_institutions": 0,
        "warnings": [],
    }
    if db_path:
        if Path(db_path).exists():
            try:
                db_people, db_insts = _load_xlsx(db_path)
                people += db_people
                insts += db_insts
                meta["eatlas_db"] = True
                meta["eatlas_db_people"] = len(db_people)
                meta["eatlas_db_institutions"] = len(db_insts)
            except Exception as e:  # noqa: BLE001 - degrade gracefully to APIs
                meta["warnings"].append(f"could not read database '{db_path}': {e}")
        else:
            meta["warnings"].append(f"configured database not found: '{db_path}'")
    else:
        meta["warnings"].append(
            "no database configured; using local cache and APIs only"
        )
    return people, insts, meta


# --------------------------------------------------------------------------
# Cache writing (grow the local known-good set over time)
# --------------------------------------------------------------------------
def _append_csv(path: Path, fields: list[str], record: dict) -> bool:
    """Append a record, creating the file/header if needed. Returns False if a
    matching entry already exists (dedupe by orcid/ror, else by name)."""
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    existing = []
    if path.exists():
        with path.open(newline="", encoding="utf-8") as fh:
            existing = list(csv.DictReader(fh))

    def key(row):
        ident = (row.get("orcid") or row.get("ror") or "").strip().lower()
        if ident:
            return ("id", ident)
        return ("name", norm(row.get("name") or
                            f"{row.get('first', '')} {row.get('last', '')}"))

    rec_key = key(record)
    for row in existing:
        if key(row) == rec_key:
            return False

    write_header = not path.exists()
    with path.open("a", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=fields)
        if write_header:
            w.writeheader()
        w.writerow({k: record.get(k, "") for k in fields})
    return True


# --------------------------------------------------------------------------
# Person matching
# --------------------------------------------------------------------------
def score_person(q_first: str, q_last: str, r_first: str, r_last: str, r_name: str) -> float:
    qf, ql = norm(q_first), norm(q_last)
    rf, rl = norm(r_first), norm(r_last)
    # Fall back to splitting the combined Name when First/Last are missing.
    if not rl and r_name:
        parts = norm(r_name).split()
        if parts:
            rl = parts[-1]
            rf = parts[0]
    last_score = ratio(ql, rl)
    if qf and rf:
        if qf == rf:
            first_score = 1.0
        elif len(qf) == 1 or len(rf) == 1:
            first_score = 1.0 if qf[0] == rf[0] else 0.25
        elif qf.startswith(rf) or rf.startswith(qf):
            first_score = 0.92
        else:
            first_score = ratio(qf, rf)
    else:
        first_score = 0.5
    return round(0.6 * last_score + 0.4 * first_score, 4)


def match_person(author: dict, people: list[dict], inst_index: dict) -> dict:
    qf = author.get("first", "")
    ql = author.get("last", "")
    q_inst = norm(author.get("institution") or "")

    scored = []
    for p in people:
        s = score_person(qf, ql, p["first"], p["last"], p["name"])
        if s >= PERSON_FLOOR:
            scored.append((s, p))
    scored.sort(key=lambda x: x[0], reverse=True)

    # If multiple strong candidates, use the institution to disambiguate.
    if q_inst and len(scored) > 1:
        top = scored[0][0]
        tied = [sp for sp in scored if top - sp[0] <= PERSON_AMBIG_DELTA]
        if len(tied) > 1:
            for i, (s, p) in enumerate(tied):
                inst_name = inst_index.get((p.get("institute") or "").strip().lower())
                bonus = 0.0
                if inst_name and ratio(q_inst, norm(inst_name)) >= 0.75:
                    bonus = 0.05
                tied[i] = (round(s + bonus, 4), p)
            tied.sort(key=lambda x: x[0], reverse=True)
            # Re-merge tied back into scored ordering.
            rest = [sp for sp in scored if top - sp[0] > PERSON_AMBIG_DELTA]
            scored = tied + rest

    candidates = [
        {
            "name": p["name"] or f"{p['first']} {p['last']}".strip(),
            "first": p["first"],
            "last": p["last"],
            "orcid": p["orcid"],
            "institute_code": p["institute"],
            "source": p.get("source"),
            "score": s,
        }
        for s, p in scored[:5]
    ]

    flags: list[str] = []
    status = "not_found"
    selected_orcid = None
    selected_source = None
    if candidates:
        best = candidates[0]["score"]
        within = [c for c in candidates if best - c["score"] <= PERSON_AMBIG_DELTA]
        if best >= PERSON_MATCH and len(within) == 1:
            status = "matched"
            selected_orcid = candidates[0]["orcid"]
            selected_source = candidates[0]["source"]
            if selected_orcid is None:
                flags.append("matched person has no ORCID in cache/database")
        elif best >= PERSON_FLOOR:
            status = "ambiguous"
            flags.append(f"{len(within)} candidate(s) within score range; manual review")
        else:
            status = "not_found"

    # ORCID conflict check against any ORCID supplied in the author text.
    given = clean_id(author.get("given_orcid"), "orcid.org")
    orcid_conflict = None
    if given and selected_orcid and norm(given) != norm(selected_orcid):
        orcid_conflict = {"author_text": given, "cache": selected_orcid}
        flags.append("ORCID in author text differs from cached ORCID")

    return {
        "status": status,
        "source": selected_source,
        "selected_orcid": selected_orcid,
        "given_orcid": given,
        "orcid_conflict": orcid_conflict,
        "candidates": candidates,
        "flags": flags,
    }


# --------------------------------------------------------------------------
# Institution matching
# --------------------------------------------------------------------------
def match_institution(query: str, institutions: list[dict]) -> dict:
    q = norm(query)
    scored = []
    for inst in institutions:
        s_name = ratio(q, norm(inst["name"]))
        s_ror = ratio(q, norm(inst["ror_name"]))
        # Token containment boost (e.g. "the university of queensland").
        boost = 0.0
        for field in (inst["name"], inst["ror_name"]):
            nf = norm(field)
            if nf and (nf in q or q in nf):
                boost = max(boost, 0.08)
        s = round(max(s_name, s_ror) + boost, 4)
        if s >= INST_FLOOR:
            scored.append((min(s, 1.0), inst))
    scored.sort(key=lambda x: x[0], reverse=True)

    candidates = [
        {
            "institution_id": inst["institution_id"],
            "name": inst["name"],
            "ror_name": inst["ror_name"],
            "ror": inst["ror"],
            "source": inst.get("source"),
            "score": s,
        }
        for s, inst in scored[:5]
    ]

    flags: list[str] = []
    status = "not_found"
    selected = None
    if candidates:
        best = candidates[0]["score"]
        within = [c for c in candidates if best - c["score"] <= 0.05]
        if best >= INST_MATCH and len(within) == 1:
            status = "matched"
            selected = candidates[0]
            if not selected["ror"]:
                flags.append("matched institution has no ROR in cache/database")
        else:
            status = "ambiguous"
            flags.append(f"{len(within)} candidate(s) within score range; manual review")

    return {
        "status": status,
        "source": (selected["source"] if selected else None),
        "selected_ror": (selected["ror"] if selected else None),
        "selected_ror_name": (selected["ror_name"] if selected else None),
        "candidates": candidates,
        "flags": flags,
    }


# --------------------------------------------------------------------------
# API fallbacks
# --------------------------------------------------------------------------
def _get_json(url: str, timeout: float = 15.0):
    req = urllib.request.Request(
        url, headers={"Accept": "application/json", "User-Agent": "pid-helper-skill"}
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.load(resp)


def orcid_api_search(first: str, last: str, limit: int = 5) -> dict:
    q = f'given-names:{first} AND family-name:{last}'
    url = "https://pub.orcid.org/v3.0/expanded-search/?" + urllib.parse.urlencode(
        {"q": q, "rows": limit}
    )
    try:
        data = _get_json(url)
    except Exception as e:  # noqa: BLE001 - report, don't crash the batch
        return {"error": str(e), "candidates": []}
    out = []
    for r in data.get("expanded-result") or []:
        oid = r.get("orcid-id")
        out.append(
            {
                "orcid": (f"https://orcid.org/{oid}" if oid else None),
                "name": " ".join(
                    x for x in [r.get("given-names"), r.get("family-names")] if x
                ),
                "institutions": r.get("institution-name") or [],
            }
        )
    return {"num_found": data.get("num-found"), "candidates": out}


def ror_api_search(query: str, limit: int = 5) -> dict:
    url = "https://api.ror.org/organizations?" + urllib.parse.urlencode({"query": query})
    try:
        data = _get_json(url)
    except Exception as e:  # noqa: BLE001
        return {"error": str(e), "candidates": []}
    out = []
    for item in (data.get("items") or [])[:limit]:
        out.append(
            {
                "ror": item.get("id"),
                "name": item.get("name"),
                "country": (item.get("country") or {}).get("country_name"),
            }
        )
    return {"num_found": data.get("number_of_results"), "candidates": out}


# --------------------------------------------------------------------------
# Resolve (batch)
# --------------------------------------------------------------------------
def resolve(spec: dict, people, institutions, use_api: bool, meta: dict | None = None) -> dict:
    meta = meta or {}
    inst_index = {i["institution_id"].strip().lower(): i["ror_name"] or i["name"]
                  for i in institutions if i["institution_id"]}

    results = []
    for author in spec.get("authors", []):
        person = match_person(author, people, inst_index)
        if use_api and person["status"] in ("not_found", "ambiguous"):
            person["api"] = orcid_api_search(author.get("first", ""), author.get("last", ""))
            person["flags"].append(
                "not resolved from cache; check API results, then cache-add to remember it")

        inst_query = author.get("institution")
        if inst_query:
            inst = match_institution(inst_query, institutions)
            if use_api and inst["status"] in ("not_found", "ambiguous"):
                inst["api"] = ror_api_search(inst_query)
                inst["flags"].append(
                    "not resolved from cache; check API results, then cache-add to remember it")
        else:
            inst = {
                "status": "missing",
                "source": None,
                "selected_ror": None,
                "selected_ror_name": None,
                "candidates": [],
                "flags": ["no institution provided in author text"],
            }

        results.append(
            {
                "id": author.get("id"),
                "query": {
                    "first": author.get("first"),
                    "last": author.get("last"),
                    "institution": author.get("institution"),
                },
                "person": person,
                "institution": inst,
            }
        )
    return {"sources": meta, "results": results}


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--db", default=None,
                    help="Path to the Excel workbook (cache). "
                         "Overrides PID_HELPER_DB and config.json.")
    ap.add_argument("--no-api", action="store_true", help="Disable ORCID/ROR API fallback.")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_res = sub.add_parser("resolve", help="Batch resolve authors from JSON (stdin or --in).")
    p_res.add_argument("--in", dest="infile", help="Input JSON file (default: stdin).")

    p_per = sub.add_parser("person", help="Look up one person (debug).")
    p_per.add_argument("--first", required=True)
    p_per.add_argument("--last", required=True)
    p_per.add_argument("--institution", default=None)
    p_per.add_argument("--given-orcid", default=None)

    p_ins = sub.add_parser("institution", help="Look up one institution (debug).")
    p_ins.add_argument("--name", required=True)

    p_cp = sub.add_parser("cache-add-person",
                          help="Append a confirmed person to the local CSV cache.")
    p_cp.add_argument("--name", help="Display name (defaults to 'Last, First').")
    p_cp.add_argument("--first", default="")
    p_cp.add_argument("--last", default="")
    p_cp.add_argument("--orcid", default="")
    p_cp.add_argument("--email", default="")
    p_cp.add_argument("--institute", default="")

    p_ci = sub.add_parser("cache-add-institution",
                          help="Append a confirmed institution to the local CSV cache.")
    p_ci.add_argument("--institution-id", dest="institution_id", default="")
    p_ci.add_argument("--name", required=True)
    p_ci.add_argument("--ror-name", dest="ror_name", default="")
    p_ci.add_argument("--ror", default="")

    args = ap.parse_args(argv)
    use_api = not args.no_api

    # Cache-writing commands do not need the full source load.
    if args.cmd == "cache-add-person":
        name = args.name or ", ".join(x for x in [args.last, args.first] if x)
        added = _append_csv(PEOPLE_CACHE, PEOPLE_FIELDS, {
            "name": name, "first": args.first, "last": args.last,
            "orcid": args.orcid, "email": args.email, "institute": args.institute,
        })
        json.dump({"added": added, "cache": str(PEOPLE_CACHE),
                   "note": ("added" if added else "already present; skipped")},
                  sys.stdout, indent=2, ensure_ascii=False)
        sys.stdout.write("\n")
        return
    if args.cmd == "cache-add-institution":
        added = _append_csv(INSTITUTIONS_CACHE, INSTITUTION_FIELDS, {
            "institution_id": args.institution_id, "name": args.name,
            "ror_name": args.ror_name or args.name, "ror": args.ror,
        })
        json.dump({"added": added, "cache": str(INSTITUTIONS_CACHE),
                   "note": ("added" if added else "already present; skipped")},
                  sys.stdout, indent=2, ensure_ascii=False)
        sys.stdout.write("\n")
        return

    people, institutions, meta = load_sources(resolve_db_path(args.db))

    if args.cmd == "resolve":
        raw = open(args.infile, encoding="utf-8").read() if args.infile else sys.stdin.read()
        spec = json.loads(raw)
        out = resolve(spec, people, institutions, use_api, meta)
    elif args.cmd == "person":
        author = {
            "first": args.first,
            "last": args.last,
            "institution": args.institution,
            "given_orcid": args.given_orcid,
        }
        out = resolve({"authors": [author]}, people, institutions, use_api, meta)
    elif args.cmd == "institution":
        out = match_institution(args.name, institutions)
        out["sources"] = meta
        if use_api and out["status"] in ("not_found", "ambiguous"):
            out["api"] = ror_api_search(args.name)
    else:  # pragma: no cover
        ap.error("unknown command")

    json.dump(out, sys.stdout, indent=2, ensure_ascii=False)
    sys.stdout.write("\n")


if __name__ == "__main__":
    main()
