from __future__ import annotations

import argparse
from pathlib import Path
from shutil import copy2

from openpyxl import load_workbook

from generator import copy_box
from template_analyzer import box_from_config


ROOT = Path(__file__).resolve().parent
BASE_TEMPLATE = ROOT / "templates" / "Beschriftung SmartStruxure ERR.xlsx"
OUTPUT = ROOT / "templates" / "SmartStruxure Master.xlsx"


def build_template(example_path: Path) -> Path:
    """Create the distributable master without modifying the reference file."""
    if not BASE_TEMPLATE.is_file():
        raise FileNotFoundError(f"Referenzdatei fehlt: {BASE_TEMPLATE}")
    if not example_path.is_file():
        raise FileNotFoundError(f"Beispieldatei fehlt: {example_path}")

    copy2(BASE_TEMPLATE, OUTPUT)
    master = load_workbook(OUTPUT)
    example = load_workbook(example_path, data_only=False)
    try:
        target = master["ASP-301-1"]
        source = example["Kälte_Extraktion_Sole"]
        special = box_from_config(
            "io_ui8_aov4",
            {
                "sheet": source.title,
                "range": "B103:M111",
                "max_channels": 12,
            },
        )
        copy_box(source, target, special, target_row=310, target_col=2)
        master.save(OUTPUT)
    finally:
        example.close()
        master.close()
    return OUTPUT


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Erzeugt die erweiterte Mastervorlage.")
    parser.add_argument("example", type=Path, help="Excel-Datei mit dem UI-8.AO-V-4-Kästchen")
    args = parser.parse_args()
    print(build_template(args.example))
