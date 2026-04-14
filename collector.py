from __future__ import annotations

import json
import sys

from rate_shopper_service import execute_collection


def main() -> None:
    if len(sys.argv) != 2:
        raise SystemExit("Uso: python collector.py config.json")

    config_path = sys.argv[1]
    with open(config_path, "r", encoding="utf-8") as file:
        config = json.load(file)

    metadata = execute_collection(config)
    print(json.dumps(metadata, ensure_ascii=False))


if __name__ == "__main__":
    main()
