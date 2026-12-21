"""Create an ACN-keyed JSON file from the NG and MAX aircraft sheets."""

from dataclasses import dataclass
from datetime import datetime
import json
import os
from pathlib import Path
import tempfile

import pandas as pd

from transformer import DebugSnapshots, load_acn_mapping


ENGINE_MODELS = {"NG": "CFM56-7B", "MAX": "LEAP-1B"}
REQUIRED_COLUMNS = ["acn", "full_tail_num"]


@dataclass(frozen=True)
class JsonExportResult:
    path: Path
    records: int
    incomplete_rows: int
    duplicate_rows: int


def read_aircraft_data(path: Path, debug: DebugSnapshots) -> pd.DataFrame:
    """Read both sheets in workbook order and add their engine models."""
    frames = []
    with pd.ExcelFile(path) as workbook:
        missing_sheets = set(ENGINE_MODELS) - set(workbook.sheet_names)
        if missing_sheets:
            raise ValueError(f"Missing worksheets: {', '.join(sorted(missing_sheets))}")

        for sheet_name in workbook.sheet_names:
            if sheet_name not in ENGINE_MODELS:
                continue
            header = pd.read_excel(workbook, sheet_name=sheet_name, header=None, nrows=1)
            if header.empty:
                raise ValueError(f"Missing column headers in {sheet_name}.")
            names = header.iloc[0].fillna("").astype(str).str.strip().str.lower()
            duplicates = names[names.ne("") & names.duplicated()].tolist()
            if duplicates:
                raise ValueError(f"Duplicate column headers in {sheet_name}: {', '.join(duplicates)}")
            missing_columns = set(REQUIRED_COLUMNS) - set(names)
            if missing_columns:
                raise ValueError(f"Missing columns in {sheet_name}: {', '.join(sorted(missing_columns))}")

            data = pd.read_excel(workbook, sheet_name=sheet_name, dtype=str, keep_default_na=False)
            data.columns = data.columns.astype(str).str.strip().str.lower()
            data = data[REQUIRED_COLUMNS].copy()
            data["engine_model"] = ENGINE_MODELS[sheet_name]
            frames.append(data)

    combined = pd.concat(frames, ignore_index=True)
    return debug.save("read_aircraft_data", combined)


def prepare_aircraft_data(
    data: pd.DataFrame, debug: DebugSnapshots
) -> tuple[pd.DataFrame, int, int]:
    """Skip incomplete rows and keep the first complete row for each ACN."""
    data = data.copy()
    data["acn"] = data["acn"].str.strip()
    data["full_tail_num"] = data["full_tail_num"].str.strip()
    incomplete = data["acn"].eq("") | data["full_tail_num"].eq("")
    incomplete_rows = int(incomplete.sum())
    data = data.loc[~incomplete].copy()
    duplicate_rows = int(data["acn"].duplicated().sum())
    data = data.drop_duplicates(subset="acn", keep="first")
    return debug.save("prepare_aircraft_data", data), incomplete_rows, duplicate_rows


def export_aircraft_json(
    input_path: str | Path, output_path: str | Path, debug: bool = False
) -> JsonExportResult:
    """Merge the uploaded aircraft data into the JSON mapping."""
    input_path = Path(input_path)
    output_path = Path(output_path)
    if input_path.resolve() == output_path.resolve():
        raise ValueError("Input and output paths must be different.")
    timestamp = datetime.now().strftime("%Y_%m_%d_%H_%M_%S_%f")
    debug_directory = output_path.parent / f"{output_path.stem}_debug_{timestamp}" if debug else None
    snapshots = DebugSnapshots(debug_directory)
    data = read_aircraft_data(input_path, snapshots)
    data, incomplete_rows, duplicate_rows = prepare_aircraft_data(data, snapshots)
    records = load_acn_mapping(output_path).to_dict(orient="index")
    records.update(data.set_index("acn").to_dict(orient="index"))
    contents = json.dumps(records, ensure_ascii=False, indent=2)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w", encoding="utf-8", dir=output_path.parent, delete=False
        ) as file:
            temp_path = Path(file.name)
            file.write(contents + "\n")
        os.replace(temp_path, output_path)
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)
    return JsonExportResult(output_path, len(data), incomplete_rows, duplicate_rows)
