"""Convert a synthetic equipment point schedule into Ignition memory tags.

This program works on local files only. It does not connect to a gateway,
PLC, building controller, database or network.
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

COLUMNS = ("equipment", "point", "data_type", "initial_value", "unit", "description")
VALID_TYPES = {"bool": "Boolean", "int": "Int4", "float": "Float8", "str": "String"}
NAME = re.compile(r"^[A-Za-z][A-Za-z0-9_]{0,63}$")
DEMO_FOLDER = "Demo_BMS"

class ValidationError(ValueError):
    """A point schedule has invalid or ambiguous engineering data."""

@dataclass(frozen=True)
class Point:
    equipment: str
    point: str
    data_type: str
    initial_value: bool | int | float | str
    unit: str
    description: str

    @property
    def path(self) -> str:
        return f"{DEMO_FOLDER}/{self.equipment}/{self.point}"

def clean_text(value: Any) -> str:
    return "" if value is None else str(value).strip()

def validate_name(value: Any, field: str) -> str:
    name = clean_text(value)
    if not NAME.fullmatch(name):
        raise ValidationError(f"{field} must start with a letter and contain only letters, digits or underscores (max 64 characters)")
    return name

def parse_value(value: Any, data_type: str) -> bool | int | float | str:
    if value is None:
        raise ValidationError("initial_value is required")
    if data_type == "bool":
        if isinstance(value, bool):
            return value
        text = clean_text(value).lower()
        if text in {"true", "1"}:
            return True
        if text in {"false", "0"}:
            return False
        raise ValidationError("bool initial_value must be true, false, 1 or 0")
    if data_type == "int":
        if isinstance(value, bool):
            raise ValidationError("int initial_value cannot be a Boolean")
        text = clean_text(value)
        if not re.fullmatch(r"[+-]?\d+", text):
            raise ValidationError("int initial_value must be a whole number")
        number = int(text)
        if not -(2**31) <= number < 2**31:
            raise ValidationError("int initial_value is outside the signed 32-bit range")
        return number
    if data_type == "float":
        if isinstance(value, bool):
            raise ValidationError("float initial_value cannot be a Boolean")
        try:
            number = float(value)
        except (TypeError, ValueError, OverflowError) as exc:
            raise ValidationError("float initial_value must be numeric") from exc
        if not math.isfinite(number):
            raise ValidationError("float initial_value must be finite")
        return number
    return str(value)

def load_points(path: Path) -> list[Point]:
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        if "Points" not in workbook.sheetnames:
            raise ValidationError("missing worksheet 'Points'")
        rows = workbook["Points"].iter_rows()
        header = next(rows, None)
        if not header:
            raise ValidationError("empty worksheet")
        actual = tuple(clean_text(cell.value) for cell in header)
        if actual != COLUMNS:
            raise ValidationError(f"expected columns in this order: {', '.join(COLUMNS)}")
        points: list[Point] = []
        errors: list[str] = []
        seen: set[tuple[str, str]] = set()
        equipment_names: dict[str, str] = {}
        for row_no, row in enumerate(rows, start=2):
            values = [cell.value for cell in row]
            if all(value is None for value in values):
                continue
            try:
                if any(cell.data_type == "f" for cell in row):
                    raise ValidationError("formulas are not allowed; supply literal values")
                equipment, name, kind, initial, unit, description = values
                equipment = validate_name(equipment, "equipment")
                name = validate_name(name, "point")
                kind = clean_text(kind).lower()
                if kind not in VALID_TYPES:
                    raise ValidationError(f"data_type must be one of {', '.join(VALID_TYPES)}")
                key = (equipment.casefold(), name.casefold())
                old_name = equipment_names.get(key[0])
                if old_name is not None and old_name != equipment:
                    raise ValidationError(f"equipment casing differs from '{old_name}'")
                if key in seen:
                    raise ValidationError(f"duplicate point '{equipment}/{name}'")
                parsed = parse_value(initial, kind)
                points.append(Point(equipment, name, kind, parsed, clean_text(unit), clean_text(description)))
                seen.add(key)
                equipment_names[key[0]] = equipment
            except (ValidationError, ValueError) as exc:
                errors.append(f"Row {row_no}: {exc}")
        if errors:
            raise ValidationError("\n".join(errors))
        if not points:
            raise ValidationError("no points found")
        return sorted(points, key=lambda p: (p.equipment, p.point))
    finally:
        workbook.close()

def build_tags(points: list[Point]) -> dict[str, Any]:
    devices: dict[str, list[dict[str, Any]]] = {}
    for point in points:
        tag = {
            "name": point.point,
            "tagType": "AtomicTag",
            "valueSource": "memory",
            "dataType": VALID_TYPES[point.data_type],
            "value": point.initial_value,
        }
        if point.unit:
            tag["engUnit"] = point.unit
        if point.description:
            tag["documentation"] = point.description
        devices.setdefault(point.equipment, []).append(tag)
    folders = [
        {"name": device, "tagType": "Folder", "tags": tags}
        for device, tags in devices.items()
    ]
    return {"tags": [{"name": DEMO_FOLDER, "tagType": "Folder", "tags": folders}]}

def write_outputs(points: list[Point], out_dir: Path, *, force: bool = False) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    json_path = out_dir / "ignition_tags.json"
    audit_path = out_dir / "point_inventory.csv"
    if not force and any(path.exists() for path in (json_path, audit_path)):
        raise ValidationError("output exists; pick a new directory or explicitly use --force")
    json_path.write_text(json.dumps(build_tags(points), indent=2, ensure_ascii=False, allow_nan=False) + "\n", encoding="utf-8")
    with audit_path.open("w", encoding="utf-8", newline="") as handle:
        fields = ("tag_path", "ignition_type", "initial_value", "unit", "description")
        writer = csv.DictWriter(handle, fieldnames=fields)
        writer.writeheader()
        for point in points:
            writer.writerow({
                "tag_path": point.path,
                "ignition_type": VALID_TYPES[point.data_type],
                "initial_value": json.dumps(point.initial_value, ensure_ascii=False),
                "unit": point.unit,
                "description": point.description,
            })

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path, help="XLSX point schedule with a Points worksheet")
    parser.add_argument("--out", type=Path, default=Path("output"), help="output directory")
    parser.add_argument("--force", action="store_true", help="replace existing output files")
    args = parser.parse_args(argv)
    try:
        points = load_points(args.workbook)
        write_outputs(points, args.out, force=args.force)
    except (OSError, ValueError, KeyError) as exc:
        print(f"Validation or file error: {exc}", file=sys.stderr)
        return 1
    print(f"Generated {len(points)} memory tags across {len({p.equipment for p in points})} equipment folders.")
    print(f"Output: {args.out / 'ignition_tags.json'} and {args.out / 'point_inventory.csv'}")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
