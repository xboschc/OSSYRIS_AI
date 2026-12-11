"""One-time setup: creates sheet 'OSSYRIS' (first sheet) in the master workbook from the
content of sheet 'OSSYRIS_0', through Excel, after backing the workbook up.

Usage:
    python Setup/create_OSSYRIS_sheet.py [workbook.xlsx]
(without argument: the workbook of the current project, see ossyris_params.project_dir)
"""
import sys
from pathlib import Path

import ossyris_setup as setup          # also puts the app folder on sys.path
import ossyris_params as op


def main():
    xlsx = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else op.find_workbook()
    df = setup.build_from_source(xlsx)
    print(f"{len(df)} parameters read from sheet '{setup.SOURCE_SHEET}' of {xlsx.name}")
    backup = op.backup_workbook(xlsx)
    print(f"Backup: {backup}")
    setup.create_sheet(xlsx, df)
    op.export_csv(op.read_params(xlsx), xlsx)
    print(f"Sheet '{op.SHEET}' created as first sheet; CSV copy written to {op.csv_path(xlsx)}")


if __name__ == "__main__":
    main()
