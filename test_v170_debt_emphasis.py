"""Regression: debt report names and balances are bold black."""
import ast
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from hybrid_debt_report_layout import build_debt_workbook

source = Path("hoytas.py").read_text(encoding="utf-8")
ast.parse(source)
assert 'report_type.startswith("Güncel Borç Dökümü - ") and row_index > 0' in source
assert '#111111' in source
records = [(1, "Ornek Cari", 125000, Decimal("3.5"), [
    ("Ornek Cari", None, None, None),
    ("Toplam beton", Decimal("3.5"), None, None),
    ("Kalan borç", None, None, 1250.0),
])]
with TemporaryDirectory() as tmp:
    wb = build_debt_workbook({"Firmalar": records, "Şahıslar": []},
                             str(Path(tmp) / "missing-logo.png"))
    ws = wb["Firmalar"]
    for label in ("Ornek Cari", "Kalan borç"):
        cell = next(ws.cell(row, 1) for row in range(1, ws.max_row + 1)
                    if ws.cell(row, 1).value == label)
        assert cell.font.bold, label
        assert cell.font.color.rgb[-6:] == "111111", label
print("Debt export emphasis tests passed")
