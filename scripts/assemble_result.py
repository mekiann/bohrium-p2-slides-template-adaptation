#!/usr/bin/env python3
"""Assemble /app/output/result.json from the run's own artefacts.

Reads adapt-report.json, check-report.json, verify-report.json (any
may be absent -> status downgraded honestly, never fabricated) and
emits the structured result: case_id, status, outputs, per-slide
evidence mapping, render/version record, metrics, sources,
uncertainty and limitations.  Extra fields required by the case's
output_contract are merged in via --contract-fields (JSON file whose
keys are preserved verbatim if not already present).

Usage:
    python3 assemble_result.py --case-id <id> --out-dir /app/output \
        [--adapt-report f] [--check-report f] [--verify-report f] \
        [--content-map f] [--contract-fields f]
"""
from __future__ import annotations

import argparse
import json
import os
import sys


def load(path):
    if path and os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    return None


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case-id", required=True)
    ap.add_argument("--out-dir", default="/app/output")
    ap.add_argument("--adapt-report")
    ap.add_argument("--check-report")
    ap.add_argument("--verify-report")
    ap.add_argument("--content-map")
    ap.add_argument("--contract-fields")
    args = ap.parse_args()

    adapt = load(args.adapt_report)
    check = load(args.check_report)
    verify = load(args.verify_report)
    cmap = load(args.content_map)
    missing = [n for n, v in (("adapt-report", adapt),
                              ("check-report", check),
                              ("verify-report", verify)) if v is None]
    failed = [n for n, v in (("check", check), ("verify", verify))
              if v and v.get("verdict") == "FAIL"]
    outputs = sorted(f for f in os.listdir(args.out_dir)
                     if os.path.isfile(os.path.join(args.out_dir, f))) \
        if os.path.isdir(args.out_dir) else []
    rendered = any(f.endswith(".pdf") for f in outputs)
    # SKILL.md Step 7: complete only if check+verify PASS and render done.
    status = ("complete" if not missing and not failed and rendered
              else "partial")
    evidence_map = []
    if cmap:
        for s in cmap["slides"]:
            evidence_map.append({
                "source_slide": s["source_slide"],
                "target_slides": s["target_slides"],
                "title": s["title"],
                "evidence_locator": s.get("evidence_locator"),
                "captions": s["captions"],
            })
    result = {
        "case_id": args.case_id,
        "status": status,
        "task": "academic presentation template and layout adaptation",
        "outputs": outputs,
        "editable_deck": next((f for f in outputs
                               if f.endswith(".pptx")), None),
        "evidence_map": evidence_map,
        "render_record": {
            "inheritance": adapt.get("inheritance") if adapt else None,
            "template": adapt.get("template") if adapt else None,
            "spec_summary": adapt.get("spec_summary") if adapt else None,
            "check_verdict": check.get("verdict") if check else None,
            "verify_verdict": verify.get("verdict") if verify else None,
            "previews": [f for f in outputs
                         if f.endswith((".pdf", ".png", ".html", ".svg"))],
        },
        "metrics": {
            "source_slides": adapt.get("source_slides") if adapt else None,
            "output_slides": adapt.get("output_slides") if adapt else None,
            "split_slides": adapt.get("splits") if adapt else None,
            "check_issues": len(check["issues"]) if check else None,
            "check_warnings": len(check["warnings"]) if check else None,
            "content_items_verified":
                verify.get("body_paragraphs_checked") if verify else None,
            "content_missing": len(verify["missing"]) if verify else None,
        },
        "sources": [adapt["source"]] if adapt and adapt.get("source")
                   else [],
        "uncertainty": (adapt.get("assumptions", []) if adapt else []) +
                       [f"missing artefact: {m}" for m in missing] +
                       [f"{f} check FAILED; see its report" for f in failed] +
                       ([] if rendered else
                        ["no rendered PDF in output dir: render check "
                         "not evidenced (Step 5)"]),
        "limitations": [
            "text-fit is estimated (textfit.py), not rendered; final "
            "overflow judgement needs the PDF/PNG render check",
            "chart rebuild covers category charts (column/bar/line/"
            "pie); scatter/xy and combo charts are flagged, not "
            "silently approximated",
        ],
        "change_record": [d for s in (adapt or {}).get("slides", [])
                          for d in s["decisions"]],
    }
    contract = load(args.contract_fields)
    if contract:
        for k, v in contract.items():
            result.setdefault(k, v)
    os.makedirs(args.out_dir, exist_ok=True)
    out = os.path.join(args.out_dir, "result.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
        f.write("\n")
    print(f"result.json -> {out} (status={status})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
