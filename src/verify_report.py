"""Check that the generated DOCX/PDF exist and contain the headline results.

This is a small integrity check, not a substitute for visual inspection.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parents[1]
RES = ROOT / "results"
DOCX = ROOT / "reports" / "项目报告_红白葡萄酒质量预测.docx"
PDF = ROOT / "reports" / "项目报告_红白葡萄酒质量预测.pdf"


def j(name):
    return json.loads((RES / name).read_text(encoding="utf-8"))


def main():
    audit = j("data_audit.json")
    reg = j("test_regression_metrics.json")
    clf = j("test_classification_metrics.json")
    leak = j("leakage_audit.json")
    import pandas as pd

    tr = pd.read_csv(RES / "cross_type_transfer.csv")
    doc = Document(DOCX)
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(cell.text)
    text = "\n".join(parts)

    expected = [
        str(audit["rows"]),
        str(audit["duplicates_total"]),
        str(audit["duplicate_groups"]),
        f"{leak['summary']['leak_rate_mean']['random'] * 100:.2f}%",
        f"{reg['rmse']:.3f}",
        f"{reg['r2']:.3f}",
        f"{clf['roc_auc']:.3f}",
        f"{clf['pr_auc']:.3f}",
        f"{clf['f1@oof_best_threshold']:.3f}",
        f"{leak['summary']['rmse_mean']['group']:.3f}",
        f"{tr.loc[(tr.train == 'red') & (tr.test == 'white'), 'rmse'].iloc[0]:.3f}",
        f"{tr.loc[(tr.train == 'white') & (tr.test == 'red'), 'rmse'].iloc[0]:.3f}",
        "逻辑回归",
    ]
    missing = [s for s in expected if s not in text]
    checks = {
        "docx_exists": DOCX.exists(),
        "pdf_exists": PDF.exists(),
        "tables": len(doc.tables),
        "images": len(doc.inline_shapes),
        "missing_text": missing,
    }
    if not missing:
        checks["docx_text"] = "all key numbers present"
    if PDF.exists():
        sig = PDF.read_bytes()[:5]
        checks["pdf_signature"] = sig.decode("ascii", "replace")
        checks["pdf_signature_ok"] = sig == b"%PDF-"
    print(json.dumps(checks, ensure_ascii=False, indent=2))
    ok = (
        checks["docx_exists"]
        and checks["pdf_exists"]
        and checks["pdf_signature_ok"]
        and not missing
        and len(doc.tables) == 11
        and len(doc.inline_shapes) == 12
    )
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
