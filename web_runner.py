"""Glue between the web page and quote_parser.py (runs inside the browser via Pyodide)."""
import json
import os

import quote_parser as qp

_layers = []


def reset():
    _layers.clear()


def add_letter(path):
    """Parse one PDF. A file that can't be read becomes a flagged row instead of stopping the run."""
    name = os.path.basename(path)
    try:
        L = qp.parse_letter(path)
        ok = True
    except Exception as e:
        L = qp.Layer(source=name, path=path)
        L.notes.append(f"Could not read this file ({type(e).__name__}). Check it opens, isn't password "
                       "protected and has a text layer (OCR scans in Acrobat), or fill this row by hand.")
        try:
            qp.apply_filename(L)
        except Exception:
            pass
        ok = False
    _layers.append(L)
    return json.dumps({"file": name, "ok": ok, "insurer": L.insurer or ""})


def _fmt(v):
    return f"{v:,.0f}" if isinstance(v, (int, float)) else ""


def finish(out_dir, template_path="", outname=""):
    layers, retention, notes = qp.build_tower(list(_layers))
    tpl = template_path or None
    ext = ".xlsm" if tpl and tpl.lower().endswith(".xlsm") else ".xlsx"
    name = (outname or "").strip() or qp.default_output_name(layers)
    for bad in '\\/:*?"<>|':
        name = name.replace(bad, "_")
    if name.lower().endswith((".xlsx", ".xlsm")):
        name = name[:-5]
    name += ext
    out = os.path.join(out_dir, name)
    qp.write_tower(tpl, out, layers, retention, notes)

    rows = []
    for L in layers:
        rows.append({
            "insurer": L.insurer or "(insurer not found)",
            "qs": f"QS{L.qs_block}" if L.qs_block else "",
            "limit": _fmt(L.limit),
            "part_of": _fmt(L.part_of) if L.part_of and L.limit and abs(L.part_of - L.limit) > 1 else "",
            "attachment": _fmt(L.attachment if L.attachment is not None else L.derived_attachment),
            "premium": _fmt(L.premium),
            "policy": L.policy_number or "",
            "followed": L.followed or "",
            "source": L.source,
            "inferred": bool(L.inferred),
            "notes": list(L.notes),
        })
    tops = [(L.attachment or 0) + (L.part_of or L.limit or 0) for L in layers if L.limit]
    return json.dumps({
        "out_path": out, "out_name": name,
        "rows": rows, "notes": list(notes),
        "retention": _fmt(retention) if retention is not None else "not found",
        "top": _fmt(max(tops)) if tops else "",
    })
