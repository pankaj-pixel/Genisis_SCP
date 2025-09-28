from pathlib import Path

# ===== File paths =====
XML_FILE_PATH   = Path(r"D:\Genis\SCP_PRODUCTION\input\Configuration_scf.xml")
EXCEL_FILE_PATH = Path(r"D:\Genis\SCP_PRODUCTION\input\RADIO_DATA.xlsx")
OUTPUT_FILE_PATH = Path(r"D:\Genis\SCP_PRODUCTION\output\newValidation_Result3.xlsx")

SHEET_NAME = "Radio 4G"

# ===== Column mapping (dynamic) =====
COLUMN_MAP = {
    "ENODEBID": ["ENODEBID", "MRBTSID", "ENBID"],
    "CELL_ID": ["CELL_ID", "CELLID", "CELL ID", "AC"],
    "OPERATOR": ["OPERATOR", "OP"],
    "MME_POOL": ["MME_POOL", "AI"],
    "LTEM": ["LTEM", "BY"],
    "NBIOT": ["NBIOT"],
    "CELL_NAME": ["CELL_NAME", "CELLNAME"],
}

# ===== MME POOL Rules =====
MME_RULES = {
    "SOUTH": {"range": range(24, 32), "expected_mmegi": "32768"},
    "NORTH": {"range": range(24, 30), "expected_mmegi": "32769"},
}

# ===== CHBW / Band Columns =====
BAND_COLUMNS = [
    "TEF_L8", "TEF_L18", "TEF_L21", "TEF_L23TD1", "TEF_L23TD2",
    "TEF_L9", "TEF_L7",
    "VF_L8", "VF_L21", "VF_IOT", "VF_L9",
]

# Debug mode
DEBUG_MODE = True  

# ===== Dynamic cell groups =====
TDD_CELLS = ["116", "126", "136", "117", "127", "137"]   
NBIOT_CELLS = ["11", "21", "31"]                        
