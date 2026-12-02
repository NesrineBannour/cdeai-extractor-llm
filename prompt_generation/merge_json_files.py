"""
Merge two JSON files with the same root structure.
Usage:
    python merge_json.py file1.json file2.json -o merged_file.json
"""

import json
import argparse
import sys


def load_json(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def merge_dicts(d1, d2, path="root"):
    result = dict(d1)

    for key, value in d2.items():
        current_path = f"{path}.{key}"

        if key not in result:
            result[key] = value
        else:
            existing = result[key]
            if isinstance(existing, dict) and isinstance(value, dict):
                result[key] = merge_dicts(existing, value, current_path)
            elif existing == value:
                pass
            else:
                print(f"⚠️  Conflict on '{current_path}': "
                      f"different values found.\n"
                      f"   File 1: {existing!r}\n"
                      f"   File 2: {value!r}\n"
                      f"   -> Values of file 2 are kept.")
                result[key] = value

    return result


def main():
    parser = argparse.ArgumentParser(
        description="Merge two json files with the same root.")
    parser.add_argument("file1", help="First JSON file")
    parser.add_argument("file2", help="Second JSON file")
    parser.add_argument("-o", "--output", default="merged.json",
                        help="Output JSON file")
    parser.add_argument("--indent", type=int, default=2,
                        help="Indentation of output JSON file")
    args = parser.parse_args()

    data1 = load_json(args.file1)
    data2 = load_json(args.file2)

    if not (isinstance(data1, dict) and isinstance(data2, dict)):
        print("Error: Both files must contain a JSON object at the root.")
        sys.exit(1)

    merged = merge_dicts(data1, data2)

    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(merged, f, ensure_ascii=False, indent=args.indent)

    print(f"\n✅ Completed merge -> {args.output}")


if __name__ == "__main__":
    main()
