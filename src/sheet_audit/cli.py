"""Command line: sheet-audit FILE.xlsx [...]"""

from __future__ import annotations

import argparse
import json
import sys
from collections import OrderedDict

from . import __version__
from .checks import RULES, SEVERITIES, Finding, check_workbook
from .xlsx import XlsxError, load

EXIT_OK, EXIT_FINDINGS, EXIT_USAGE = 0, 1, 2
_SHOW = 8


def render_text(path: str, findings: list[Finding], limit: int = _SHOW) -> str:
    lines = [f"{path}"]
    if not findings:
        lines.append("  no findings")
        return "\n".join(lines)
    by_sheet: "OrderedDict[tuple, list[Finding]]" = OrderedDict()
    for f in findings:
        by_sheet.setdefault((f.severity, f.rule, f.sheet), []).append(f)
    for (sev, rule, sheet), fs in by_sheet.items():
        name = RULES[rule][0]
        where = ", ".join(f.cell for f in fs[:limit]) + (f" (+{len(fs) - limit} more)" if len(fs) > limit else "")
        lines.append(f"  {sev:<7} {rule} {name}  {sheet}: {where}")
        first = fs[0]
        lines.append(f"            {first.message}" if len(fs) == 1 else f"            e.g. {first.cell}: {first.message}")
    counts = {s: sum(1 for f in findings if f.severity == s) for s in SEVERITIES}
    lines.append("  " + ", ".join(f"{n} {s}" for s, n in counts.items() if n) )
    return "\n".join(lines)


def render_github(path: str, findings: list[Finding]) -> str:
    out = []
    for f in findings:
        level = {"error": "error", "warning": "warning", "info": "notice"}[f.severity]
        msg = f"{f.rule} {f.name}: {f.sheet}!{f.cell}: {f.message}".replace("%", "%25").replace("\r", "%0D").replace("\n", "%0A")
        out.append(f"::{level} file={path},title={f.rule} {f.name}::{msg}")
    return "\n".join(out)


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="sheet-audit", description="Audit .xlsx workbooks for broken formulas.")
    p.add_argument("files", nargs="*", help=".xlsx files")
    p.add_argument("--format", choices=("text", "json", "github"), default="text")
    p.add_argument("--select", help="comma-separated rule ids to run (default: all except opt-in rules)")
    p.add_argument("--ignore", help="comma-separated rule ids to skip")
    p.add_argument("--all", action="store_true", help="also run opt-in rules (SA023)")
    p.add_argument("--fail-on", choices=("error", "warning", "info", "never"), default="error",
                   help="exit 1 when a finding at this level or worse exists (default: error)")
    p.add_argument("--list-rules", action="store_true")
    p.add_argument("--version", action="version", version=f"sheet-audit {__version__}")
    a = p.parse_args(argv)

    if a.list_rules:
        for rid, (name, sev, on, desc) in RULES.items():
            print(f"{rid}  {sev:<7} {name:<26} {desc}{'' if on else '  [opt-in]'}")
        return EXIT_OK
    if not a.files:
        p.print_usage(sys.stderr)
        print("sheet-audit: give at least one .xlsx file", file=sys.stderr)
        return EXIT_USAGE

    def ids(s: str | None) -> set[str]:
        return {x.strip().upper() for x in s.split(",") if x.strip()} if s else set()

    sel, ign = ids(a.select), ids(a.ignore)
    bad = (sel | ign) - set(RULES)
    if bad:
        print(f"sheet-audit: unknown rule id(s): {', '.join(sorted(bad))}", file=sys.stderr)
        return EXIT_USAGE
    chosen = sel or {k for k, v in RULES.items() if v[2] or a.all}
    chosen -= ign

    worst = len(SEVERITIES)
    results = []
    status = EXIT_OK
    for path in a.files:
        try:
            wb = load(path)
        except XlsxError as e:
            print(f"sheet-audit: {e}", file=sys.stderr)
            status = EXIT_USAGE
            continue
        fs = check_workbook(wb, chosen)
        results.append((path, fs))
        for f in fs:
            worst = min(worst, SEVERITIES.index(f.severity))

    if a.format == "json":
        print(json.dumps([{"file": p_, "findings": [f.as_dict() for f in fs]} for p_, fs in results], indent=2, ensure_ascii=False))
    elif a.format == "github":
        for p_, fs in results:
            if fs:
                print(render_github(p_, fs))
    else:
        print("\n\n".join(render_text(p_, fs) for p_, fs in results))

    if status == EXIT_USAGE:
        return EXIT_USAGE
    if a.fail_on != "never" and worst <= SEVERITIES.index(a.fail_on):
        return EXIT_FINDINGS
    return EXIT_OK
