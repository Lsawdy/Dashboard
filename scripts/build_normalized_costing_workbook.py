from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from costing_normalizer import save_normalized_workbook  # noqa: E402


def main() -> None:
    if len(sys.argv) != 3:
        raise SystemExit("Usage: build_normalized_costing_workbook.py <input_xlsx> <output_xlsx>")

    input_path = Path(sys.argv[1])
    output_path = Path(sys.argv[2])
    result = save_normalized_workbook(input_path, output_path)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
