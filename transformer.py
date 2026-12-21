"""Transform an airline event workbook into the FDS workbook format."""

from pathlib import Path
from typing import TypeVar
import json

import pandas as pd
from openpyxl.styles import Alignment, Font


PandasValue = TypeVar("PandasValue", pd.DataFrame, pd.Series)


class DebugSnapshots:
    """Write numbered snapshots as each transformation completes."""

    def __init__(self, directory: Path | None = None):
        self.directory = directory
        self.count = 0
        if directory is not None:
            directory.mkdir(parents=True, exist_ok=False)

    def save(self, name: str, value: PandasValue) -> PandasValue:
        if self.directory is not None:
            self.count += 1
            path = self.directory / f"{self.count:03d}_{name}.csv"
            value.to_csv(path, index=True, index_label="dataframe_index", mode="x")
        return value


ENGINE_SHEETS = {
    "LEAP-1B": "LEAP-1B",
    "LEAP-1A": "LEAP-1A33",
    "LEAP-1A33": "LEAP-1A33",
    "CFM56-5B": "CFM56-5B",
    "CFM56-5B7": "CFM56-5B",
    "CFM56-7B": "CFM56-7B",
    "GE90-115": "GE90-115",
    "GENX1B70": "GENX",
    "GENX1B74/75": "GENX",
}
SHEET_NAMES = ["LEAP-1B", "LEAP-1A33", "CFM56-5B", "CFM56-7B", "GE90-115", "GENX"]
SWA_SHEET_NAMES = ["LEAP-1B", "CFM56-7B"]
SWA_REMARK_COLUMNS = ["DESCRIPTION", "Log Book Discrepancy", "CORR_ACTION", "Log Book FACT"]
REMOVAL_PATTERN = r"\b(?:removed|replaced|R\s*&\s*R|RPLC|RPLCD)\b"
SWAP_PATTERN = r"\b(?:SWAPPED|SWPD)\b"
FAN_DAMAGE_PATTERN = r"\b(?:blades?|chip|nic|nick|nik)\b"
ACOUSTIC_PATTERN = r"\b(?:accoustic|acoustic|acustic|abradable|abradble|abradible)\b"
SERVICEABLE_PATTERN = r"\bserviceable\b|\bwithin\s+limits\b"
ACN_MAPPING_PATH = Path(__file__).resolve().parent / "acn_mapping.json"
REQUIRED_COLUMNS = ["ENGINE", "REMARKS", "ATA", "TO_MINS", "EVENTS", "AIRCRAFT", "SKD_DT", "DEP_STA"]
OUTPUT_COLUMNS = [
    "FDS Remarks 1", "FDS Remarks 2", "Event Type", "AC Tail", "Position",
    "Operator", "Event date YYYY-MM-DD", "Event Cause", "Station", "Remarks",
    "Status", "Symptom 1", "Symptom 2", "Symptom 3", "Disruption Type", "Measurement Name",
    "Delay Time", "Side Effect", "ATA Code", "Subject", "Std Name", "Part Class",
    "Category", "Action", "Part Number", "Serial Number", "PSE Cause Code",
    "PSE Subject", "PSE Std Name", "PSE Part Class", "PSE Part Number",
    "PSE Serial Number", "PSE Number of Parts", "PSE Defect Name", "PSE Defect Location",
]

ENGINE_POSITION_PATTERNS = {
    1: [
        r"1\s*eng", r"1\s*engine", r"eng\s*1", r"eng\s*#\s*1",
        r"engine\s*1", r"engine\s*#\s*1", r"eng\s*one", r"engine\s*one",
        r"LFT\s*ENG", r"LEFT\s*ENG", r"LEFT\s*ENGINE", r"no\s*1\s*eng",
        r"no\s*1\s*engine", r"number\s*1\s*engine", r"number\s*one\s*engine",
        r"E1", r"\bLT\b", r"LH", r"L\seng",
    ],
    2: [
        r"2\s*eng", r"2\s*engine", r"eng\s*2", r"eng\s*#\s*2",
        r"engine\s*2", r"engine\s*#\s*2", r"eng\s*two", r"engine\s*two",
        r"RGHT\s*ENG", r"RIGHT\s*ENG", r"RIGHT\s*ENGINE", r"no\s*2\s*eng",
        r"no\s*2\s*engine", r"number\s*2\s*engine", r"number\s*two\s*engine",
        r"E2", r"\bRT\b", r"RH", r"R\seng",
    ],
}
ACRONYMS = {
    r"\bGT\b": "Gated", r"\bSKD\b": "Scheduled", r"\bSKED\b": "Scheduled",
    r"\bWX\b": "Ramp Closures", r"\bCLR\b": "Clear", r"\bMX\b": "Maintenance",
    r"\bMTX\b": "Maintenance", r"\bDMG\b": "Damage", r"\bAC\b": "Aircraft",
    r"\bTA\b": "ATA Code", r"\bTS\b": "Troubleshoot", r"\bSVC\b": "Service",
    r"\bDLYS\b": "Delays", r"\bINOP\b": "Inoperative",
}
SYMPTOM_PATTERNS = {
    "ELECTRICAL": r"\b(?:ignition|ign|igniter|exciter)\b",
    "PRESSURE-INDICATION": r"\bfuel\s+filter\s+bypass\b",
    "BIRD - FOD Ingestion": r"(?:bird|fod)",
    "LEAKS": r"(?:leakage|leak|puddle)",
    "VIBRATION - INDICATION": r"(?:vibration|vibes|vibe)",
    "CONSUMPTION - INDICATION": r"consumption",
    "STARTING": r"start",
    "TEMPERATURE - INDICATION": r"(?:temperature|temp)",
    "OIL": r"oil",
    "WARNING/INDICATION": r"(?:fault|warning|indication)",
    "INSPECTION": r"(?:inspection|insp)",
}
SYMPTOM_2 = {
    "ELECTRICAL": "IGNITION",
    "PRESSURE-INDICATION": "FUEL",
    "WARNING/INDICATION": "WARNING MESSAGE",
    "VIBRATION - INDICATION": "VIBRATION",
    "CONSUMPTION - INDICATION": "OIL",
    "TEMPERATURE - INDICATION": "EGT",
    "STARTING": "FAILED",
    "OIL": "SERVICING",
}


def contains(text: pd.Series, pattern: str) -> pd.Series:
    """Match a case-insensitive regular expression against a text column."""
    return text.str.contains(pattern, case=False, regex=True, na=False)


def read_input(
    path: Path, debug: DebugSnapshots | None = None, airline: str = "SWA"
) -> pd.DataFrame:
    """Choose the input reader for the selected airline."""
    if airline == "SWA":
        return read_swa_input(path, debug)
    if airline == "AAL":
        return read_aal_input(path, debug)
    if airline == "SKW":
        return read_skw_input(path, debug)
    raise ValueError(f"Unsupported airline: {airline}")


def read_aal_input(path: Path, debug: DebugSnapshots | None = None) -> pd.DataFrame:
    """Placeholder for the AAL input format."""
    raise NotImplementedError("AAL input processing is not implemented yet. Please select SWA.")


def read_skw_input(path: Path, debug: DebugSnapshots | None = None) -> pd.DataFrame:
    """Placeholder for the SKW input format."""
    raise NotImplementedError("SKW input processing is not implemented yet. Please select SWA.")


def read_swa_input(path: Path, debug: DebugSnapshots | None = None) -> pd.DataFrame:
    """Read the entire first SWA worksheet, requiring an ACN header."""
    debug = debug if debug is not None else DebugSnapshots()
    with pd.ExcelFile(path) as workbook:
        sheet_name = workbook.sheet_names[0]
        header = pd.read_excel(workbook, sheet_name=sheet_name, header=None, nrows=1)
        if header.empty:
            raise ValueError(f"Missing ACN header in first worksheet: {sheet_name}")
        names = header.iloc[0].fillna("").astype(str).str.strip().str.upper()
        duplicates = names[names.ne("") & names.duplicated()].tolist()
        if duplicates:
            raise ValueError(f"Duplicate column headers in {sheet_name}: {', '.join(duplicates)}")
        required = (set(REQUIRED_COLUMNS) - {"ENGINE", "AIRCRAFT", "TO_MINS", "EVENTS", "REMARKS"}) | {
            "ACN", "DELAY_TIME", "CANCELLATION",
        } | {column.upper() for column in SWA_REMARK_COLUMNS}
        missing = sorted(required - set(names))
        if missing:
            raise ValueError(f"Missing columns in first worksheet {sheet_name}: {', '.join(missing)}")
        column_types = {header.iloc[0, index]: str for index in names.index[names.eq("ACN")]}
        data = pd.read_excel(workbook, sheet_name=sheet_name, dtype=column_types)
        data.columns = data.columns.astype(str).str.strip().str.upper()
        data = data.rename(columns={column.upper(): column for column in SWA_REMARK_COLUMNS})
        data = data.dropna(how="all")
        return debug.save("read_input", data)


def load_acn_mapping(path: Path) -> pd.DataFrame:
    """Load a validated mapping, or an empty mapping if none has been uploaded."""
    columns = ["full_tail_num", "engine_model"]
    if not path.exists():
        return pd.DataFrame(columns=columns)
    with path.open(encoding="utf-8") as file:
        records = json.load(file)
    if not isinstance(records, dict):
        raise ValueError(f"Invalid aircraft mapping: {path}")
    for acn, value in records.items():
        if (
            not isinstance(value, dict)
            or not isinstance(value.get("full_tail_num"), str)
            or not isinstance(value.get("engine_model"), str)
        ):
            raise ValueError(f"Invalid aircraft mapping for ACN {acn}: {path}")
    return pd.DataFrame.from_dict(records, orient="index").reindex(columns=columns)


def apply_swa_mapping(data: pd.DataFrame, mapping: pd.DataFrame) -> pd.DataFrame:
    """Use mapped engine and tail values, keeping originals for unmatched ACNs."""
    data = data.copy()
    acns = data["ACN"].astype("string").str.strip()
    mapped_engine = acns.map(mapping["engine_model"])
    mapped_tail = acns.map(mapping["full_tail_num"]).astype("string")
    matched = mapped_engine.isin(SWA_SHEET_NAMES) & mapped_tail.fillna("").str.strip().ne("")
    for column in ("ENGINE", "AIRCRAFT"):
        if column not in data.columns:
            data[column] = pd.Series(index=data.index, dtype=object)
        else:
            data[column] = data[column].astype(object)
    data.loc[matched, "ENGINE"] = mapped_engine.loc[matched]
    data.loc[matched, "AIRCRAFT"] = mapped_tail.loc[matched]
    return data


def row_numbers(mask: pd.Series) -> str:
    """Return the Excel row numbers for a validation error."""
    return ", ".join(str(index + 2) for index in mask.index[mask])


def get_swa_remarks(data: pd.DataFrame) -> pd.Series:
    """Join nonblank, distinct source values in their original column order."""
    remarks = pd.Series("", index=data.index, name="REMARKS", dtype="string")
    previous_values: list[pd.Series] = []
    for column in SWA_REMARK_COLUMNS:
        values = data[column].astype("string").fillna("").str.strip()
        include = values.ne("")
        for previous in previous_values:
            include = include & values.ne(previous)
        separator = remarks.ne("").map({True: ";", False: ""})
        combined = remarks + separator + values
        remarks = remarks.where(~include, combined)
        previous_values.append(values)
    return remarks


def clean_remarks(
    remarks: pd.Series, debug: DebugSnapshots | None = None, preserve_semicolons: bool = False
) -> pd.Series:
    """Apply the original spacing, cleaning and acronym-expansion rules."""
    debug = debug if debug is not None else DebugSnapshots()
    has_submission = contains(remarks, "SUBMITTED BY VIANET")
    before_submission = remarks.str.upper().str.split("SUBMITTED BY VIANET", n=1).str[0]
    text = remarks.where(~has_submission, before_submission)
    text = text.str.replace(r"(\d{2,})([a-zA-Z]{2,})", r"\1 \2", regex=True)
    text = text.str.replace(r"([a-zA-Z]{2,})(\d{2,})", r"\1 \2", regex=True)
    text = text.str.replace(r"(NICK)[^a-zA-Z0-9\s]+", r"\1", regex=True)
    text = text.str.replace(r"[$:]", " ", regex=True)
    special_characters = r"[^a-zA-Z0-9\s\-&/;]" if preserve_semicolons else r"[^a-zA-Z0-9\s\-&/]"
    text = text.str.replace(special_characters, "", regex=True)
    text = text.str.replace(r"UNCONTROLLABLE|DMR|DM", "", case=False, regex=True)
    text = text.str.replace(r"(?:OUT|IN)BOUND\s*CODE\s*MT[0-9]", "", case=False, regex=True)
    single_letters = (
        r"(?<![a-zA-Z0-9_])[a-zA-Z](?![a-zA-Z0-9_])"
        if preserve_semicolons
        else r"(?:^|[^a-zA-Z0-9_])([a-zA-Z])(?:[^a-zA-Z0-9_]|$)"
    )
    text = text.str.replace(single_letters, " ", regex=True)
    text = text.str.replace(r"\b(\w{3})3(\w{2})\b", r"\1 3\2", regex=True)
    for pattern, replacement in ACRONYMS.items():
        text = text.str.replace(pattern, replacement, regex=True)
    text = text.str.replace("\n", " ", regex=False)
    text = text.str.strip()
    return debug.save("clean_remarks", text)


def get_delay_time(values: pd.Series) -> pd.Series:
    """Convert delay minutes to integers and reject missing or invalid values."""
    delays = pd.to_numeric(values, errors="coerce")
    invalid_delay = delays.isna() | delays.isin([float("inf"), float("-inf")])
    if invalid_delay.any():
        raise ValueError(f"Invalid TO_MINS at Excel rows: {row_numbers(invalid_delay)}")
    # int() in the original app truncates fractional delay values toward zero.
    return delays.astype("int64")


def get_swa_delay_time(values: pd.Series) -> pd.Series:
    """Treat missing, negative and invalid SWA delays as no delay."""
    delays = pd.to_numeric(values, errors="coerce")
    invalid = delays.lt(0) | delays.isin([float("inf"), float("-inf")])
    return delays.mask(invalid).fillna(0)


def get_swa_event_type(delays: pd.Series, cancellations: pd.Series) -> pd.Series:
    """Classify SWA events using delay minutes first, then cancellation data."""
    cancellation_text = cancellations.astype("string").str.strip()
    has_cancellation = cancellation_text.notna() & ~cancellation_text.str.lower().isin(["", "nan"])
    event_type = pd.Series("NON DnC event", index=delays.index)
    event_type.loc[delays.eq(0) & has_cancellation] = "FLIGHT CANCEL"
    event_type.loc[delays.gt(0) & delays.le(15)] = "NOT Reporatable > 15 MINS (LOWER DELAY)"
    event_type.loc[delays.gt(15)] = "FLIGHT DELAY"
    return event_type


def get_engine_sheet(values: pd.Series) -> pd.Series:
    """Find the output sheet for each engine."""
    engines = values.fillna("").astype(str).str.strip().str.upper().map(ENGINE_SHEETS)
    if engines.isna().any():
        raise ValueError(f"Unsupported or missing ENGINE at Excel rows: {row_numbers(engines.isna())}")
    return engines


def get_position(remarks: pd.Series) -> pd.Series:
    """Determine the engine position from the original remarks."""
    left = contains(remarks, "|".join(ENGINE_POSITION_PATTERNS[1]))
    right = contains(remarks, "|".join(ENGINE_POSITION_PATTERNS[2]))
    both = contains(remarks, r"both") | (left & right)
    position = pd.Series("", index=remarks.index, dtype=object)
    position.loc[left] = 1
    position.loc[right] = 2
    position.loc[both] = "BOTH"
    return position


def get_symptom_1(remarks: pd.Series) -> pd.Series:
    """Find the first matching symptom for each remark."""
    symptom = pd.Series("GENERAL OPERATION", index=remarks.index)
    unmatched = pd.Series(True, index=remarks.index)
    for label, pattern in SYMPTOM_PATTERNS.items():
        matches = unmatched & contains(remarks, pattern)
        symptom.loc[matches] = label
        unmatched.loc[matches] = False
    return symptom


def get_symptom_2(remarks: pd.Series, symptom: pd.Series) -> pd.Series:
    """Determine the second symptom using the first symptom and original remarks."""
    symptom_2 = symptom.map(SYMPTOM_2).fillna("GENERAL")
    leaks = symptom.eq("LEAKS")
    symptom_2.loc[leaks] = "PLEASE CONFIRM"
    symptom_2.loc[leaks & contains(remarks, "oil")] = "OIL"
    symptom_2.loc[leaks & contains(remarks, "fuel")] = "FUEL"
    return symptom_2


def get_symptom_3(symptom_1: pd.Series) -> pd.Series:
    """Classify leak severity and electrical problems."""
    symptom_3 = pd.Series("", index=symptom_1.index)
    symptom_3.loc[contains(symptom_1, "leaks")] = "MINOR"
    symptom_3.loc[symptom_1.eq("ELECTRICAL")] = "CONTINUOUS PROBLEMS"
    symptom_3.loc[symptom_1.eq("PRESSURE-INDICATION")] = "FILTER DELTA P LITE ON"
    return symptom_3


def get_swa_std_name(symptom_1: pd.Series, symptom_2: pd.Series) -> pd.Series:
    """Identify engine assemblies for SWA oil and fuel leaks."""
    std_name = pd.Series("", index=symptom_1.index)
    engine_leak = symptom_1.eq("LEAKS") & symptom_2.isin(["OIL", "FUEL"])
    std_name.loc[engine_leak] = "ENGINE ASSY"
    return std_name


def get_swa_subject(std_name: pd.Series) -> pd.Series:
    """Assign the engine assembly subject."""
    subject = pd.Series("", index=std_name.index)
    subject.loc[std_name.eq("ENGINE ASSY")] = "72-00-00"
    return subject


def get_swa_part_number(std_name: pd.Series, engines: pd.Series) -> pd.Series:
    """Select the engine assembly part number for each SWA sheet."""
    part_numbers = {"LEAP-1B": "2540M10G01", "CFM56-7B": "1887M40G01"}
    part_number = engines.map(part_numbers).fillna("")
    return part_number.where(std_name.eq("ENGINE ASSY"), "")


def get_category(remarks: pd.Series) -> pd.Series:
    """Classify removal and swap before fan or acoustic inspections."""
    fan_inspection = contains(remarks, r"\bfan\b") & contains(remarks, FAN_DAMAGE_PATTERN)
    inspection = fan_inspection | contains(remarks, ACOUSTIC_PATTERN)
    category = pd.Series("", index=remarks.index)
    category.loc[inspection] = "INSPECTION"
    category.loc[contains(remarks, SWAP_PATTERN)] = "REMOVED"
    category.loc[contains(remarks, REMOVAL_PATTERN)] = "REMOVED"
    return category


def get_action(remarks: pd.Series, category: pd.Series) -> pd.Series:
    """Choose the action for the matched category."""
    action = pd.Series("", index=remarks.index)
    inspection = category.eq("INSPECTION")
    action.loc[inspection] = "TEST"
    action.loc[inspection & contains(remarks, SERVICEABLE_PATTERN)] = "SERVICEABLE"
    removed = category.eq("REMOVED")
    action.loc[removed & contains(remarks, SWAP_PATTERN)] = "SWAPPED"
    action.loc[removed & contains(remarks, REMOVAL_PATTERN)] = "REMOVED & REPLACE"
    return action


def get_side_effect(remarks: pd.Series, delays: pd.Series) -> pd.Series:
    """Determine the side effect, giving cancellations the highest priority."""
    side_effect = pd.Series("NO SIDE EFFECT", index=remarks.index)
    side_effect.loc[contains(remarks, "swap")] = "AIRCRAFT SWAP"
    side_effect.loc[contains(remarks, "OTS|Aircraft Out of Service|AOS")] = "AOG"
    side_effect.loc[delays.eq(0)] = "CANCELLATION"
    return side_effect


def get_fds_remarks_1(cleaned_remarks: pd.Series) -> pd.Series:
    """Mark thrust-reverser-related remarks as not reportable."""
    matches = contains(cleaned_remarks, r"T/R|\brev\b|reverser")
    return matches.map({True: "Not Reportable - TR Related", False: ""})


def format_event_date(dates: pd.Series) -> pd.Series:
    """Format valid dates and use NA for invalid or numeric values."""
    date_text = dates.astype("string")
    numeric_date = date_text.str.fullmatch(r"[+-]?\d+(?:\.\d+)?", na=False)
    return pd.to_datetime(
        date_text.mask(numeric_date), format="mixed", errors="coerce"
    ).dt.strftime("%Y-%m-%d").fillna("NA")


def get_disruption_type(delays: pd.Series) -> pd.Series:
    """Classify zero-minute events as cancellations."""
    disruption = pd.Series("DELAY", index=delays.index)
    disruption.loc[delays.eq(0)] = "CANCELLATION"
    return disruption


def get_measurement_name(delays: pd.Series) -> pd.Series:
    """Choose the measurement for each delay or cancellation."""
    measurement = pd.Series("DELAY MINUTES", index=delays.index)
    measurement.loc[delays.eq(0)] = "CANCELLATION"
    return measurement


def format_ata(values: pd.Series) -> pd.Series:
    """Append the ATA suffix and insert separators."""
    ata = values.astype(str) + "00"
    return ata.str.replace(r"(?<=\d)(?=(\d\d)+\b)", "-", regex=True)


def transform_data(
    data: pd.DataFrame, debug: DebugSnapshots | None = None, airline: str = "SWA"
) -> pd.DataFrame:
    """Select airline-specific value calculations without changing the output schema."""
    debug = debug if debug is not None else DebugSnapshots()
    if airline == "SWA":
        return transform_swa_data(data, debug)
    if airline == "AAL":
        return transform_aal_data(data, debug)
    if airline == "SKW":
        return transform_skw_data(data, debug)
    raise ValueError(f"Unsupported airline: {airline}")


def transform_swa_data(data: pd.DataFrame, debug: DebugSnapshots) -> pd.DataFrame:
    """Calculate SWA values using all rows and the four remarks source columns."""
    delays = debug.save("get_swa_delay_time", get_swa_delay_time(data["DELAY_TIME"]))
    event_type = debug.save("get_swa_event_type", get_swa_event_type(delays, data["CANCELLATION"]))
    engines = debug.save("get_engine_sheet", get_engine_sheet(data["ENGINE"]))
    unsupported = ~engines.isin(SWA_SHEET_NAMES)
    if unsupported.any():
        raise ValueError(f"ENGINE is not supported for SWA at Excel rows: {row_numbers(unsupported)}")
    missing_tail = data["AIRCRAFT"].isna() | data["AIRCRAFT"].astype("string").str.strip().eq("")
    if missing_tail.any():
        raise ValueError(f"Missing AIRCRAFT for unmatched ACN at Excel rows: {row_numbers(missing_tail)}")
    remarks = debug.save("get_swa_remarks", get_swa_remarks(data))
    missing_remarks = remarks.eq("")
    if missing_remarks.any():
        raise ValueError(f"Missing REMARKS at Excel rows: {row_numbers(missing_remarks)}")
    return build_output(data, delays, event_type, remarks, engines, "SWA", debug)


def transform_aal_data(data: pd.DataFrame, debug: DebugSnapshots) -> pd.DataFrame:
    """Keep the existing column calculations until AAL-specific rules are provided."""
    return transform_legacy_data(data, debug, "AAL")


def transform_skw_data(data: pd.DataFrame, debug: DebugSnapshots) -> pd.DataFrame:
    """Keep the existing column calculations until SKW-specific rules are provided."""
    return transform_legacy_data(data, debug, "SKW")


def transform_legacy_data(data: pd.DataFrame, debug: DebugSnapshots, airline: str) -> pd.DataFrame:
    """Preserve the original delay filter and remarks for non-SWA calculations."""
    delays = debug.save("get_delay_time", get_delay_time(data["TO_MINS"]))
    eligible = delays.eq(0) | delays.ge(15)
    data = data.loc[eligible].copy()
    delays = delays.loc[eligible]
    event_type = data["EVENTS"]
    engines = debug.save("get_engine_sheet", get_engine_sheet(data["ENGINE"]))
    missing_remarks = data["REMARKS"].isna()
    if missing_remarks.any():
        raise ValueError(f"Missing REMARKS at Excel rows: {row_numbers(missing_remarks)}")
    remarks = data["REMARKS"].astype(str)
    return build_output(data, delays, event_type, remarks, engines, airline, debug)


def build_output(
    data: pd.DataFrame, delays: pd.Series, event_type: pd.Series,
    remarks: pd.Series, engines: pd.Series, airline: str, debug: DebugSnapshots,
) -> pd.DataFrame:
    """Assign calculated values to the same output columns for every airline."""
    missing_ata = data["ATA"].isna()
    if missing_ata.any():
        raise ValueError(f"Missing ATA at Excel rows: {row_numbers(missing_ata)}")

    position = debug.save("get_position", get_position(remarks))
    symptom_1 = debug.save("get_symptom_1", get_symptom_1(remarks))
    symptom_2 = debug.save("get_symptom_2", get_symptom_2(remarks, symptom_1))
    side_effect = debug.save("get_side_effect", get_side_effect(remarks, delays))
    cleaned = clean_remarks(remarks, debug, preserve_semicolons=airline == "SWA")

    output = pd.DataFrame("", index=data.index, columns=OUTPUT_COLUMNS)
    output["FDS Remarks 1"] = debug.save("get_fds_remarks_1", get_fds_remarks_1(cleaned))
    output["Event Type"] = event_type
    output["AC Tail"] = data["AIRCRAFT"]
    output["Position"] = position
    output["Operator"] = airline
    output["Event date YYYY-MM-DD"] = debug.save("format_event_date", format_event_date(data["SKD_DT"]))
    output["Station"] = data["DEP_STA"]
    output["Remarks"] = cleaned
    output["Status"] = "Close"
    output["Symptom 1"] = symptom_1
    output["Symptom 2"] = symptom_2
    output["Symptom 3"] = debug.save("get_symptom_3", get_symptom_3(symptom_1))
    output["Disruption Type"] = debug.save("get_disruption_type", get_disruption_type(delays))
    output["Measurement Name"] = debug.save("get_measurement_name", get_measurement_name(delays))
    output["Delay Time"] = delays
    output["Side Effect"] = side_effect
    output["ATA Code"] = debug.save("format_ata", format_ata(data["ATA"]))
    output["Category"] = debug.save("get_category", get_category(remarks))
    output["Action"] = debug.save("get_action", get_action(remarks, output["Category"]))
    if airline == "SWA":
        output["Std Name"] = debug.save("get_swa_std_name", get_swa_std_name(symptom_1, symptom_2))
        output["Subject"] = debug.save("get_swa_subject", get_swa_subject(output["Std Name"]))
        output["Part Number"] = debug.save(
            "get_swa_part_number", get_swa_part_number(output["Std Name"], engines)
        )
    output["_sheet"] = engines
    return debug.save("transform_data", output)


def transform_workbook(
    input_path: str | Path, output_path: str | Path, debug: bool = False, airline: str = "SWA"
) -> Path:
    """Read an input workbook and create the airline's output sheets."""
    input_path, output_path = Path(input_path), Path(output_path)
    if input_path.resolve() == output_path.resolve():
        raise ValueError("Input and output paths must be different.")
    if output_path.exists():
        raise FileExistsError(f"Output file already exists: {output_path}")
    debug_directory = output_path.parent / f"{output_path.stem}_debug" if debug else None
    snapshots = DebugSnapshots(debug_directory)
    data = read_input(input_path, snapshots, airline=airline)
    if airline == "SWA":
        mapping = load_acn_mapping(ACN_MAPPING_PATH)
        data = snapshots.save("apply_swa_mapping", apply_swa_mapping(data, mapping))
    result = transform_data(data, snapshots, airline=airline)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl", mode="x") as writer:
        sheet_names = SWA_SHEET_NAMES if airline == "SWA" else SHEET_NAMES
        for sheet_name in sheet_names:
            sheet_data = result.loc[result["_sheet"].eq(sheet_name), OUTPUT_COLUMNS]
            sheet_data.to_excel(writer, sheet_name=sheet_name, index=False)
            for cell in writer.sheets[sheet_name][1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center")
    return output_path
