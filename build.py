"""Build Off Plan: python build.py  ->  output/Off_Plan_FY2022.xlsx plus answer key and truth files."""

import subprocess
import sys
from pathlib import Path

from offplan import generate, workbook

OUT = Path(__file__).parent / "output"
XLSX = OUT / "Off_Plan_FY2022.xlsx"


def recalc(src: Path, dest_dir: Path) -> Path:
    """Open in headless LibreOffice, which recalculates every formula, and save a copy with cached values."""
    dest_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run(["/Applications/LibreOffice.app/Contents/MacOS/soffice", "--headless", "--norestore",
                    "-env:UserInstallation=file:///tmp/lo_offplan", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                    "--outdir", str(dest_dir), str(src)], check=True, capture_output=True)
    return dest_dir / src.name


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    ds = generate.build()
    workbook.write(ds, XLSX)
    ds.answer_key.to_csv(OUT / "answer_key.csv", index=False)
    ds.decoys.to_csv(OUT / "decoys.csv", index=False)
    ds.truth.to_csv(OUT / "truth_pnl.csv")
    print(f"wrote {XLSX} ({len(ds.gl)} ledger lines, {len(ds.answer_key)} planted errors)")
    if "--recalc" in sys.argv:
        print("recalculated:", recalc(XLSX, OUT / "recalculated"))
