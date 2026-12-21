import re
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

# Engine regex patterns
ENGINE_POSITION_PATTERNS = {
    1: [
        r'1\s*eng',
        r'1\s*engine',
        r'eng\s*1',
        r'eng\s*#\s*1',
        r'engine\s*1',
        r'engine\s*#\s*1',
        r'eng\s*one',
        r'engine\s*one',
        r'LFT\s*ENG',
        r'LEFT\s*ENG',
        r'LEFT\s*ENGINE',
        r'no\s*1\s*eng',
        r'no\s*1\s*engine',
        r'number\s*1\s*engine',
        r'number\s*one\s*engine',
        r'E1',
        r'\bLT\b',
        r'LH',
        r'L\seng'
    ],
    2: [
        r'2\s*eng',
        r'2\s*engine',
        r'eng\s*2',
        r'eng\s*#\s*2',
        r'engine\s*2',
        r'engine\s*#\s*2',
        r'eng\s*two',
        r'engine\s*two',
        r'RGHT\s*ENG',
        r'RIGHT\s*ENG',
        r'RIGHT\s*ENGINE',
        r'no\s*2\s*eng',
        r'no\s*2\s*engine',
        r'number\s*2\s*engine',
        r'number\s*two\s*engine',
        r'E2',
        r'\bRT\b',
        r'RH',
        r'R\seng',
    ]
}

# Acronyms to be expanded
ACRONYMS = {
    r'\bGT\b': 'Gated',
    r'\bSKD\b': 'Scheduled',
    r'\bSKED\b': 'Scheduled',
    r'\bWX\b': 'Ramp Closures',
    r'\bCLR\b': 'Clear',
    r'\bMX\b': 'Maintenance',
    r'\bMTX\b': 'Maintenance',
    r'\bDMG\b': 'Damage',
    r'\bAC\b': 'Aircraft',
    r'\bTA\b': 'ATA Code',
    r'\bTS\b': 'Troubleshoot',
    r'\bSVC\b': 'Service',
    r'\bDLYS\b': 'Delays',
    r'\bINOP\b': 'Inoperative'
}

# Symptoms mappings
INDICATION_SYMPTOMS = {
    "WARNING/INDICATION": r'(fault|warning)',
    "VIBRATION - INDICATION": r'(vibration|vibes|vibe)'
}

SYMPTOMS_1 = {
    "BIRD - FOD Ingestion": r'(bird|fod)',
    "LEAKS": r'(leakage|leak)',
    "VIBRATION - INDICATION": r'(vibration|vibes|vibe)',
    "CONSUMPTION - INDICATION": r'consumption',
    "STARTING": r'start',
    "TEMPERATURE - INDICATION": r'(temperature|temp)',
    "OIL": r'(oil(s)?)|(oil(s)?\s*(and|&)?\s*servic)|((?=.*oil)(?=.*servici).*)',
    "WARNING/INDICATION": r'(fault|warning|indication)',
    "INSPECTION": r'(inspection|insp)',
}

SYMPTOMS_2 = {
    "GENERAL": "INSPECTION",
    "GENERAL": "GENERAL OPERATION",
    "WARNING MESSAGE": "WARNING/INDICATION",
    "VIBRATION": "VIBRATION - INDICATION",
    "OIL": "CONSUMPTION - INDICATION",
    "EGT": "TEMPERATURE - INDICATION",
    "FAILED": "STARTING",
    "SERVICING": "OIL",
    # Special condition
    "": "LEAKS"
}


def get_symptom_1(remarks: str) -> str:
    for symptom, pattern in SYMPTOMS_1.items():
        # Pattern is found
        if re.search(pattern, remarks, re.IGNORECASE):
            return symptom

    return "GENERAL OPERATION"


def get_symptom_2(remarks: str, symptom_1: str) -> str:
    """Symptom 2 value is based on the outcome of symptom 1."""
    
    for symptom, value in SYMPTOMS_2.items():
        if symptom_1 == value:
            if value == "LEAKS":
                if 'fuel' in remarks.lower():
                    return 'FUEL'
                elif 'oil' in remarks.lower():
                    return 'OIL'
                else:
                    return 'PLEASE CONFIRM'
            else:
                return symptom

    return "GENERAL"


def get_engine_position(remarks: str) -> int | str | None:
    """Matches the remarks against all engine patterns for both one and two and when a match is found, return the engine position or BOTH if both engine positions are found in the remarks."""

    # Start with BOTH engines search
    if re.search(r'(both\s*engine)|(engine\s*both)|(both)', remarks, re.IGNORECASE):
        return "BOTH"

    found = []
    for position, patterns in ENGINE_POSITION_PATTERNS.items():
        for pattern in patterns:
            if re.search(pattern, remarks, re.IGNORECASE):
                found.append(position)
                break

    # Return None if no engine position is found in remarks
    if not found:
        return None

    # Return BOTH if both patterns are found
    if len(found) > 1:
        return "BOTH"
    else:
        return found[0]


def clean_remarks(remarks: str) -> str:
    """Performs some data cleanup on the remarks column and returns the new reformed string."""

    # Delete special characters after NICK
    remarks = re.sub(r'(NICK)[^a-zA-Z0-9\s]+', r'\1', remarks)

    # Replace $ and : with spaces
    remarks = re.sub(
        pattern=r'($|:)',
        repl=" ", 
        string=remarks,
        flags=re.IGNORECASE
    )

    # Remove all special characters except spaces, -, & and /
    remarks = re.sub(r'[^a-zA-Z0-9\s\-&/]', "", remarks)
    
    # Remove UNCONTROLLABLE, DM and DMR
    remarks = re.sub(
        pattern=r'(UNCONTROLLABLE|DMR|DM)',
        repl="", 
        string=remarks,
        flags=re.IGNORECASE
    )
    
    # Remove inbound/outbound code with MT# where # is any number
    remarks = re.sub(
        pattern=r'(OUT|IN)BOUND\s*CODE\s*MT[0-9]',
        repl="", 
        string=remarks,
        flags=re.IGNORECASE
    )

    # Remove any standalone letter surrounded by spaces or special characters
    # pattern = r'(?<![a-zA-Z0-9\s])\b[a-zA-Z]\b(?![a-zA-Z0-9\s])'
    # pattern = r'\b[a-zA-Z]\b'
    pattern = r'(?:^|[^a-zA-Z0-9_])([a-zA-Z])(?:[^a-zA-Z0-9_]|$)'
    remarks = re.sub(pattern, " ", remarks)

    # Split 6 long code with 3 as 4th character
    pattern = r'\b(\w{3})3(\w{2})\b'
    remarks = re.sub(pattern, r"\1 3\2", remarks)

    # Replace acronyms for full text if found
    for abbrv, full in ACRONYMS.items():
        remarks = re.sub(abbrv, full, remarks)
    remarks = re.sub("\n", " ", remarks)
    return remarks.strip()


def check_cowl_rev(remarks: str) -> bool:
    """Checks the remarks column string after cleaning for the occurence of the defined patterns and returns True if any of them are found. Returns False otherwise.
    
    Keyword arguments:
    remarks -- Content of the remarks column post cleaning
    Return: True or False.
    """
     
    patterns = [
        r'T\/R',
        r'\brev\b',
        # r'cowl',
        # r'cowling',
        r'reverser',
        r'thrust reverser',
    ]

    for pattern in patterns:
        if re.search(pattern, remarks, re.IGNORECASE):
            return "Not Reportable - TR Related"
    #         return True

    # return False
    return ""


def cancellation_check(remarks: str) -> bool:
    """Checks the remarks column string after cleaning for cancellation keywords indicating a cancelled flight.
    
    Keyword arguments:
    remarks -- Content of the remarks column post cleaning
    Return: True or False.
    """

    patterns = [
        r'\bCXDL\b',
        r'\bCXLD\b',
        r'\bCNLD\b',
        r'\bcancelled\b',
        r'\bcancellation\b',
    ]

    for pattern in patterns:
        if re.search(pattern, remarks, re.IGNORECASE):
            return True
        
    return False


def get_side_effect(remarks: str) -> str:
    """Checks the remarks column again for certain phrases which it uses to determine what the Side Effect column will contain."""

    side_effects = {
        'AOG': ['OTS', 'Aircraft Out of Service', 'AOS'],
        'AIRCRAFT SWAP': ['Swap']
    }

    for key, values in side_effects.items():
        if any([value.lower() in remarks.lower() for value in values]):
            return key

    return 'NO SIDE EFFECT'


def add_spaces(remarks: str) -> str:
    """Adds spaces between letters/numbers and numbers/letters."""

    remarks = re.sub(r'(\d{2,})([a-zA-Z]{2,})', r'\1 \2', remarks)
    remarks = re.sub(r'([a-zA-Z]{2,})(\d{2,})', r'\1 \2', remarks)

    return remarks


def format_ata(code: str) -> str:
    """Formats the ATA code to produce the 6 digit hyphenated format."""

    # Append 00 and add hyphen with regex
    code += "00"
    code = re.sub(r'(?<=\d)(?=(\d\d)+\b)', "-", code)

    return code


def get_col(headers: dict[str, int], column_header: str) -> int:
    """Takes a dictionary of the header mappings with their column letter and returns the column number."""

    return headers[column_header]


def get_working_sheet(parent_wb: Workbook) -> Worksheet:
    """Cycles through the parent file workbook and returns the sheet with the data to be formatted."""

    for name in parent_wb.sheetnames:
        sheet = parent_wb.get_sheet_by_name(name)
        first_row = sheet[1]
        cell_values = [cell.value for cell in first_row]
        if "engine".upper() in cell_values:
            return sheet
