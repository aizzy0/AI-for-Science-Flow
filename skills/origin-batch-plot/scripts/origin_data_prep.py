#!/usr/bin/env python3
"""Inspect data files destined for Origin and stage ASCII-path copies to import.

Two subcommands:

  inspect   Report the shape of each file so the user can decide whether any
            row must be removed after import. Never modifies anything.

  prepare   Write import-ready copies into an ASCII-path scratch directory.
            By default every row is kept. Row removal happens only when the
            caller passes --drop-rows, i.e. after the user has decided.

Row indices are 1-based and count DATA rows, so row 1 is the first line after
the header row. This matches how Origin numbers rows once a file is imported:
the header becomes column long names and the next line becomes row 1.

Origin cannot import from a path containing non-ASCII characters, so `prepare`
always writes to the ASCII `--outdir`. File *contents* are written as UTF-8 so
non-ASCII characters inside the data (degree signs or unit symbols in column
labels, for example) survive.
"""

from __future__ import annotations

import argparse
import os
import sys

# Emit UTF-8 regardless of the host console codepage, so degree signs and
# other non-ASCII characters in headers are readable in the report.
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

ENCODINGS = ("utf-8-sig", "utf-8", "gb18030", "cp1252", "latin-1")


def read_lines(path):
    """Decode a text file, trying a few encodings. Returns (lines, encoding)."""
    with open(path, "rb") as fh:
        raw = fh.read()
    for enc in ENCODINGS:
        try:
            return raw.decode(enc).splitlines(), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace").splitlines(), "utf-8(replace)"


def looks_like_axis_row(fields):
    """Heuristic for the label row some exports put under the header.

    Such a row starts at 0 and then sweeps upward across the remaining columns.
    Axis-tick rows look like 0, 10, 20, ...; time or wavelength index rows look
    like 0.00, 1.18, 2.37, ... which increase but not evenly. Both are labels,
    not measurements, so the test is monotonic increase rather than a constant
    step. Reporting it is advisory only: the caller decides whether it is dropped.
    """
    if len(fields) < 4:
        return False
    try:
        first = float(fields[0])
        vals = [float(x) for x in fields[1:]]
    except (ValueError, IndexError):
        return False
    if abs(first) > 1e-9:
        return False
    if len(vals) < 3:
        return False
    return all(vals[i + 1] > vals[i] for i in range(len(vals) - 1))


def preview(fields, limit=6):
    shown = fields[:limit]
    tail = ", ..." if len(fields) > limit else ""
    return " | ".join(shown) + tail


def cmd_inspect(args):
    rc = 0
    for path in args.files:
        print("=" * 78)
        print("FILE   :", path)
        if not os.path.isfile(path):
            print("  !! not found")
            rc = 1
            continue
        ascii_path = all(ord(c) < 128 for c in os.path.abspath(path))
        print("  path is ASCII-safe for Origin impasc :", "YES" if ascii_path else "NO  <-- must be copied")
        lines, enc = read_lines(path)
        body = [l for l in lines if l.strip()]
        print("  encoding      :", enc)
        print("  non-empty lines:", len(body))
        if not body:
            print("  !! empty file")
            rc = 1
            continue
        header = body[0].split("\t")
        print("  column count  :", len(header))
        print("  header        :", preview(header))
        print("  data preview (first %d data rows):" % args.preview)
        for i in range(1, min(1 + args.preview, len(body))):
            fields = body[i].split("\t")
            flag = "   <-- looks like an AXIS/LABEL row, not data" if looks_like_axis_row(fields) else ""
            print("    row %-3d (%2d cols): %s%s" % (i, len(fields), preview(fields), flag))
        n_data = len(body) - 1
        print("  data rows after header:", n_data)
        print("  -> if trimmed, indices passed to --drop-rows count these data rows")
    return rc


def parse_pairs(items):
    pairs = []
    for item in items:
        if "=" in item:
            tag, path = item.split("=", 1)
        else:
            tag = os.path.splitext(os.path.basename(item))[0]
            path = item
        tag = "".join(ch if (ch.isalnum() or ch in "._-") else "_" for ch in tag)
        if not tag:
            raise SystemExit("empty tag derived for %r; pass TAG=PATH" % item)
        pairs.append((tag, path))
    return pairs


def cmd_prepare(args):
    pairs = parse_pairs(args.sources)
    os.makedirs(args.outdir, exist_ok=True)
    drop = sorted({int(x) for x in args.drop_rows.split(",") if x.strip() != ""})
    if drop:
        print("row trimming requested: dropping data rows %s from every input" % drop)
    else:
        print("no row trimming requested: every row is kept (default)")
    print()

    rc = 0
    for tag, path in pairs:
        if not os.path.isfile(path):
            print("%-18s !! not found: %s" % (tag, path))
            rc = 1
            continue
        lines, enc = read_lines(path)
        body = [l for l in lines if l.strip()]
        if not body:
            print("%-18s !! empty file" % tag)
            rc = 1
            continue
        header, data = body[0], body[1:]
        out_of_range = [r for r in drop if r < 1 or r > len(data)]
        applied = [r for r in drop if 1 <= r <= len(data)]
        kept = list(data)
        for r in sorted(applied, reverse=True):
            del kept[r - 1]
        out_path = os.path.join(args.outdir, tag + ".txt")
        with open(out_path, "w", encoding="utf-8", newline="") as fh:
            fh.write(header + "\n")
            if kept:
                fh.write("\n".join(kept) + "\n")
        print("%-18s %s" % (tag, os.path.basename(path)))
        print("   source    : %s encoding, %d non-empty lines" % (enc, len(body)))
        print("   columns   : %d" % len(header.split("\t")))
        print("   data rows : %d -> %d" % (len(data), len(kept)))
        if applied:
            print("   dropped   : %s" % applied)
        if out_of_range:
            print("   !! ignored drop indices outside 1..%d: %s" % (len(data), out_of_range))
            rc = 1
        print("   written   : %s" % out_path)
    return rc


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p1 = sub.add_parser("inspect", help="report file shape; changes nothing")
    p1.add_argument("files", nargs="+")
    p1.add_argument("--preview", type=int, default=3, help="how many data rows to show (default 3)")
    p1.set_defaults(func=cmd_inspect)

    p2 = sub.add_parser("prepare", help="write import-ready ASCII-path copies")
    p2.add_argument("sources", nargs="+", help="PATH, or TAG=PATH to control the output name")
    p2.add_argument("--outdir", required=True, help="ASCII-only destination directory")
    p2.add_argument("--drop-rows", default="", help="comma-separated 1-based DATA row indices to drop; default keeps every row")
    p2.set_defaults(func=cmd_prepare)

    args = ap.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
