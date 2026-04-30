from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from costing_normalizer import build_normalized_costing_frames  # noqa: E402


def main() -> None:
    if len(sys.argv) != 3:
        raise SystemExit("Usage: build_krebet_categorized_data.py <input_xlsx> <output_json>")

    input_path = Path(sys.argv[1])
    output_path = Path(sys.argv[2])
    output_path.parent.mkdir(parents=True, exist_ok=True)

    payload = build_normalized_costing_frames(input_path.read_bytes(), input_path.name)
    json_ready = {
        "title": payload["title"],
        "descriptions": payload["descriptions"],
        "money_columns": payload["money_columns"],
        "package_groups": payload["package_groups"],
        "frames": {
            name: frame.to_dict(orient="records")
            for name, frame in payload["frames"].items()
        },
    }
    output_path.write_text(json.dumps(json_ready, ensure_ascii=False, indent=2), encoding="utf-8")
    print(output_path)


if __name__ == "__main__":
    main()
