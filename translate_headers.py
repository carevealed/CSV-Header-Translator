#!/usr/bin/env python3
r"""
translate_headers.py -- California Revealed CSV header translator
=================================================================
Translate CA-R CSV column headers in BOTH directions:

    machine  ->  human   (e.g. obj_call_number        -> Call Number)
    human    ->  machine (e.g. Call Number            -> obj_call_number)

Only the header row is changed. Every data row is copied through unchanged,
preserving quoting and in-cell delimiters (';', the pilcrow, etc.).

The translation table lives in a plain, version-controlled file: mapping.csv
(two columns: machine_name,human_label). Anyone with Python can run this tool
against mapping.csv -- no Excel, no openpyxl, no internal dictionary needed.

DAMS maintainers refresh mapping.csv from the metadata dictionary with
--rebuild-mapping (this is the ONLY mode that needs openpyxl). A rebuild adds
newly-defined fields without overwriting labels you've already curated.

Runs the same on Windows and macOS.
-----------------------------------------------------------------------------
QUICK START

  Translate (auto-detects direction):
      python translate_headers.py input.csv

  Force a direction:
      python translate_headers.py input.csv --direction to-human
      python translate_headers.py input.csv --direction to-machine

  Point at a specific mapping file or output name:
      python translate_headers.py input.csv --mapping mapping.csv -o out.csv

  Refresh mapping.csv from the dictionary (DAMS only; needs openpyxl):
      python translate_headers.py --rebuild-mapping \
          --dictionary CaliforniaRevealed_Metadata_Dictionary.xlsx

On Windows PowerShell/CMD the commands are identical (use ^ instead of \ only
if you split a command across lines in CMD).
-----------------------------------------------------------------------------
"""

import argparse
import csv
import sys
from datetime import date
from pathlib import Path

# Output filename tags by operation:
#   HRLT = Human Readable Label Translated   (machine -> human)
#   MRLT = Machine Readable Label Translated (human   -> machine)
OP_TAG = {"to-human": "HRLT", "to-machine": "MRLT"}

# --- dictionary column names (used only by --rebuild-mapping) ----------------
HEADER_LABEL_COL = "Field Name"                 # human-readable
MACHINE_EXPORT_COL = "Machine Name (Exports)"   # matches CSV headers

# --- qualifiers appended only when two machine fields share one human label --
# Longest matching prefix wins. Edit mapping.csv directly to override any label.
COLLISION_QUALIFIERS = [
    ("obj_av_item_parts__", "AV Item"),
    ("obj_print_item_parts__", "Print Item"),
    ("obj_collection_guide__url", "URL"),
    ("obj_collection_guide__title", "Title"),
    ("obj_cdm_url", "URL"),
    ("obj_cdm_number", "Number"),
    ("obj_prsv_duration_string", "Preservation"),
    ("obj_funder", "Grant"),
    ("obj_creator__name_label_funder_role", "Creator Role"),
]

DEFAULT_MAPPING = "mapping.csv"


# =============================================================================
# Mapping file I/O
# =============================================================================
def load_mapping(mapping_path):
    """Read mapping.csv -> (machine->human dict, human->machine dict)."""
    p = Path(mapping_path)
    if not p.exists():
        sys.exit(
            f"ERROR: mapping file not found: {p}\n"
            f"       Expected a 2-column CSV (machine_name,human_label).\n"
            f"       If you are the DAMS maintainer, create it with:\n"
            f"         python {Path(__file__).name} --rebuild-mapping "
            f"--dictionary <dictionary.xlsx>"
        )
    to_human, to_machine = {}, {}
    with open(p, encoding="utf-8-sig", newline="") as f:
        for row in csv.reader(f):
            if not row or not row[0].strip() or row[0].lstrip().startswith("#"):
                continue
            if len(row) < 2:
                continue
            machine, human = row[0].strip(), row[1].strip()
            if machine.lower() in ("machine_name", "machine name (exports)"):
                continue  # header line
            if not machine or not human:
                continue
            to_human.setdefault(machine, human)
            to_machine.setdefault(human, machine)
    if not to_human:
        sys.exit(f"ERROR: mapping file {p} has no usable rows.")
    return to_human, to_machine


def write_mapping(mapping_path, pairs):
    """pairs: list of (machine, human). Writes a tidy, comment-headed file."""
    with open(mapping_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        f.write("# California Revealed header mapping (machine_name,human_label)\n")
        f.write("# Edit human labels here and commit -- this file is the source of truth.\n")
        f.write("# Re-running --rebuild-mapping keeps your edits and only adds new fields.\n")
        w.writerow(["machine_name", "human_label"])
        for machine, human in pairs:
            w.writerow([machine, human])


# =============================================================================
# Rebuild mapping.csv from the dictionary (DAMS maintainer path)
# =============================================================================
def qualifier_for(machine_name):
    best = None
    for prefix, label in COLLISION_QUALIFIERS:
        if machine_name.startswith(prefix) and (best is None or len(prefix) > len(best[0])):
            best = (prefix, label)
    return best[1] if best else None


def read_dictionary(dictionary_path):
    """Return ordered list of (machine, raw_human) from every sheet that has both cols."""
    try:
        import openpyxl
    except ImportError:
        sys.exit("ERROR: --rebuild-mapping needs openpyxl.  Run:  pip install openpyxl")
    wb = openpyxl.load_workbook(dictionary_path, data_only=True, read_only=True)
    pairs, seen = [], set()
    for ws in wb.worksheets:
        header_row, cols = None, {}
        for r, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
            vals = [str(v).strip() if v is not None else "" for v in row]
            if HEADER_LABEL_COL in vals:
                header_row = r
                for c, v in enumerate(vals):
                    if v:
                        cols[v] = c
                break
        if header_row is None or HEADER_LABEL_COL not in cols or MACHINE_EXPORT_COL not in cols:
            continue
        fn, mn = cols[HEADER_LABEL_COL], cols[MACHINE_EXPORT_COL]
        for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
            if row is None:
                continue
            machine = row[mn] if mn < len(row) else None
            human = row[fn] if fn < len(row) else None
            if machine is None or human is None:
                continue
            m, h = str(machine).strip(), str(human).strip()
            if m and h and m not in seen:
                seen.add(m)
                pairs.append((m, h))
    wb.close()
    return pairs


def disambiguate(pairs):
    """Given (machine, raw_human) pairs, return (machine, unique_human) pairs."""
    counts = {}
    for _, h in pairs:
        counts[h] = counts.get(h, 0) + 1
    out, seen = [], {}
    for machine, human in pairs:
        label = human
        if counts.get(human, 0) > 1:
            q = qualifier_for(machine)
            label = f"{human} ({q})" if q else f"{human} [{machine}]"
        if label in seen:
            seen[label] += 1
            label = f"{label} {seen[label]}"
        else:
            seen[label] = 1
        out.append((machine, label))
    return out


def rebuild_mapping(dictionary_path, mapping_path):
    dict_pairs = disambiguate(read_dictionary(dictionary_path))
    existing = {}
    if Path(mapping_path).exists():
        existing, _ = load_mapping(mapping_path)  # machine -> human (curated)
    final, added = [], []
    for machine, default_label in dict_pairs:
        if machine in existing:
            final.append((machine, existing[machine]))       # keep curated label
        else:
            final.append((machine, default_label))
            added.append((machine, default_label))
    dict_machines = {m for m, _ in dict_pairs}
    removed = [m for m in existing if m not in dict_machines]
    write_mapping(mapping_path, final)
    print(f"Rebuilt {mapping_path} from {dictionary_path}")
    print(f"  total fields:   {len(final)}")
    print(f"  newly added:    {len(added)}")
    for m, l in added:
        print(f"      + {m}  ->  {l}")
    if removed:
        print(f"  no longer in dictionary (kept in mapping.csv; remove by hand if desired):")
        for m in removed:
            print(f"      ? {m}  ->  {existing[m]}")


# =============================================================================
# Translate
# =============================================================================
def detect_direction(headers, to_human, to_machine):
    machine_hits = sum(1 for h in headers if h in to_human)
    human_hits = sum(1 for h in headers if h in to_machine)
    if machine_hits >= human_hits:
        return "to-human", machine_hits, human_hits
    return "to-machine", machine_hits, human_hits


def _serialize_field(field, quoting, delimiter=",", quotechar='"'):
    """Return the field text, quoted per the chosen policy. Escapes quotes by doubling.

    quoting:
      minimal  -- quote only when the field contains delimiter, quotechar, CR or LF
      preserve -- minimal, plus quote any non-empty field with leading/trailing
                  whitespace (protects trailing spaces from being trimmed downstream)
      all      -- quote every non-empty field (closest to a 'quote everything' export)
    """
    special = (delimiter in field) or (quotechar in field) or ("\r" in field) or ("\n" in field)
    need = special
    if quoting == "all":
        need = need or (field != "")
    elif quoting == "preserve":
        need = need or (field != "" and field != field.strip())
    # 'minimal' -> need == special
    if need:
        return quotechar + field.replace(quotechar, quotechar * 2) + quotechar
    return field


def translate_file(in_path, out_path, table, in_enc, out_enc,
                   quoting="preserve", line_ending="crlf"):
    """table: dict mapping current header -> translated header. Unknowns pass through.

    Only the header row is translated; data values are re-emitted byte-for-byte,
    with quoting/line-ending controlled by the given policy.
    """
    term = "\r\n" if line_ending == "crlf" else "\n"
    delimiter, quotechar = ",", '"'
    skipped = []
    with open(in_path, encoding=in_enc, newline="") as f:
        reader = csv.reader(f)
        try:
            headers = next(reader)
        except StopIteration:
            sys.exit("ERROR: input CSV is empty.")
        new_headers = []
        for h in headers:
            if h in table:
                new_headers.append(table[h])
            else:
                new_headers.append(h)     # keep as-is, do not drop the column
                skipped.append(h)

        def emit(out, row):
            out.write(delimiter.join(_serialize_field(v, quoting, delimiter, quotechar)
                                     for v in row) + term)

        with open(out_path, "w", encoding=out_enc, newline="") as out:
            emit(out, new_headers)
            for row in reader:
                emit(out, row)
    return headers, skipped


def build_output_path(in_path, direction, output_dir):
    """<name>_HRLT_YYYY-MM-DD.csv (to-human) or <name>_MRLT_YYYY-MM-DD.csv (to-machine)."""
    tag = OP_TAG[direction]
    today = date.today().isoformat()  # YYYY-MM-DD
    name = f"{in_path.stem}_{tag}_{today}.csv"
    folder = Path(output_dir) if output_dir else in_path.parent
    return folder / name


def is_generated(path):
    """True if a filename looks like one we already produced (avoid re-translating)."""
    stem = path.stem
    return "_HRLT_" in stem or "_MRLT_" in stem


def process_one(in_path, to_human, to_machine, forced_direction,
                output_dir, explicit_output, in_enc, out_enc,
                quoting="preserve", line_ending="crlf"):
    """Translate a single CSV. Returns (direction, out_path, headers, skipped)."""
    with open(in_path, encoding=in_enc, newline="") as f:
        peek = next(csv.reader(f), [])
    if forced_direction == "auto":
        direction, mh, hh = detect_direction(peek, to_human, to_machine)
        detect_note = f"(machine matches={mh}, human matches={hh})"
    else:
        direction, detect_note = forced_direction, "(forced)"

    table = to_human if direction == "to-human" else to_machine
    out_path = Path(explicit_output) if explicit_output else build_output_path(in_path, direction, output_dir)
    if output_dir:
        Path(output_dir).mkdir(parents=True, exist_ok=True)

    headers, skipped = translate_file(in_path, out_path, table, in_enc, out_enc,
                                      quoting=quoting, line_ending=line_ending)

    translated = len(headers) - len(skipped)
    print(f"\n{in_path.name}")
    print(f"  direction : {direction} {detect_note}")
    print(f"  output    : {out_path}")
    print(f"  columns   : {len(headers)} total | {translated} translated | {len(skipped)} skipped")
    if skipped:
        print(f"  UNRECOGNIZED ({len(skipped)}) -- kept as-is, not translated:")
        for h in skipped:
            print(f"      {h}")
        underscored = [h for h in skipped if "_" in h]
        if underscored:
            print("  NOTE: these look like machine field names (underscores) but are not in the")
            print("        mapping. Please contact the DAMS team to update the dictionary/mapping:")
            for h in underscored:
                print(f"      {h}")
    return direction, out_path, headers, skipped


def main():
    ap = argparse.ArgumentParser(
        description="Translate CA-R CSV headers between machine and human names (both directions)."
    )
    ap.add_argument("input_csv", nargs="?",
                    help="A CSV file OR a folder containing CSV files")
    ap.add_argument("--direction", choices=["auto", "to-human", "to-machine"], default="auto",
                    help="Translation direction (default: auto-detect)")
    ap.add_argument("--mapping", default=DEFAULT_MAPPING,
                    help=f"Mapping CSV (default: {DEFAULT_MAPPING} next to this script)")
    ap.add_argument("-o", "--output", default=None,
                    help="Explicit output path (single-file input only)")
    ap.add_argument("--output-dir", default=None,
                    help="Write outputs to this folder (default: alongside each input file)")
    ap.add_argument("--in-encoding", default="utf-8-sig")
    ap.add_argument("--out-encoding", default="utf-8-sig",
                    help="utf-8-sig keeps Excel happy on Windows and macOS (default)")
    ap.add_argument("--quoting", choices=["minimal", "preserve", "all"], default="preserve",
                    help="Field quoting policy. preserve (default) protects fields with "
                         "leading/trailing spaces so they can't be trimmed downstream; "
                         "all quotes every non-empty field; minimal quotes only when required.")
    ap.add_argument("--line-ending", choices=["crlf", "lf"], default="crlf",
                    help="Row terminator. crlf (default) is the CSV standard and Excel-safe; "
                         "lf matches CA-R DAMS exports.")
    # maintainer mode
    ap.add_argument("--rebuild-mapping", action="store_true",
                    help="DAMS only: regenerate mapping.csv from the dictionary (needs openpyxl)")
    ap.add_argument("--dictionary", default=None,
                    help="Path to the metadata dictionary .xlsx (used with --rebuild-mapping)")
    args = ap.parse_args()

    # Resolve mapping path relative to the script if a bare default is used.
    mapping_path = args.mapping
    if mapping_path == DEFAULT_MAPPING and not Path(mapping_path).exists():
        beside = Path(__file__).resolve().parent / DEFAULT_MAPPING
        if beside.exists():
            mapping_path = str(beside)

    # ---- maintainer: rebuild mapping.csv ----
    if args.rebuild_mapping:
        if not args.dictionary:
            sys.exit("ERROR: --rebuild-mapping requires --dictionary <dictionary.xlsx>")
        if not Path(args.dictionary).exists():
            sys.exit(f"ERROR: dictionary not found: {args.dictionary}")
        rebuild_mapping(args.dictionary, args.mapping)  # write to the requested path
        return

    # ---- translate ----
    if not args.input_csv:
        ap.error("input_csv is required (unless using --rebuild-mapping)")
    in_path = Path(args.input_csv)
    if not in_path.exists():
        sys.exit(f"ERROR: input not found: {in_path}")

    to_human, to_machine = load_mapping(mapping_path)

    # Build the list of files to process.
    if in_path.is_dir():
        if args.output:
            sys.exit("ERROR: -o/--output is for a single file. For a folder use --output-dir.")
        files = sorted(p for p in in_path.glob("*.csv") if p.is_file())
        # Don't re-translate our own outputs or the mapping file.
        skip_names = {Path(mapping_path).name.lower(), "mapping.csv"}
        files = [p for p in files if not is_generated(p) and p.name.lower() not in skip_names]
        if not files:
            sys.exit(f"No untranslated .csv files found in folder: {in_path}")
        print(f"Batch mode: {len(files)} file(s) in {in_path}")
        print(f"Mapping   : {mapping_path}")
    else:
        files = [in_path]
        print(f"Mapping   : {mapping_path}")

    total_skipped = 0
    problem_files = []
    for f in files:
        _, _, _, skipped = process_one(
            f, to_human, to_machine, args.direction,
            args.output_dir, args.output if not in_path.is_dir() else None,
            args.in_encoding, args.out_encoding,
            quoting=args.quoting, line_ending=args.line_ending,
        )
        total_skipped += len(skipped)
        if skipped:
            problem_files.append((f.name, len(skipped)))

    # ---- batch summary ----
    if len(files) > 1:
        print("\n" + "=" * 60)
        print(f"SUMMARY: {len(files)} file(s) processed, "
              f"{total_skipped} unrecognized header(s) total.")
        if problem_files:
            print("Files with unrecognized headers:")
            for name, n in problem_files:
                print(f"    {name}: {n}")
        else:
            print("All headers recognized in every file.")
        print("=" * 60)
    elif total_skipped == 0:
        print("\nAll headers recognized and translated.")


if __name__ == "__main__":
    main()
