SHEET_TABS = [
    "Q-KOEM",
    "Q-PROM",
    "Q-GEN",
    "Q-KICH",
    "OC-UPVC",
    "OC-ALUMINIUM",
    "PLT MESH",
    "HARDWARE",
    "GLASS",
    "GLASS RATE",
]

SHEET_COLORS = {
    "Q-KOEM": "#b8e0d2",
    "Q-PROM": "#fff200",
    "Q-GEN": "#fff200",
    "Q-KICH": "#159947",
    "OC-UPVC": "#ff0000",
    "OC-ALUMINIUM": "#ff0000",
    "PLT MESH": "#00b0f0",
    "HARDWARE": "#00b0f0",
    "GLASS": "#00b0f0",
    "GLASS RATE": "#d99694",
}

# Columns that Excel calculates via formulas; do not overwrite with plain text
FORMULA_COLS_BY_SHEET = {
    "Q-KOEM": {"R", "S", "Z", "AA", "AC", "AD", "AG", "AH", "AI", "AK", "AL", "AM", "AN"},
    "Q-GEN": {"R", "S", "Z", "AA", "AC", "AD", "AG", "AH", "AI", "AK", "AL", "AM", "AN"},
    "Q-PROM": {"Z", "AA", "AC", "AD", "AG", "AH", "AI", "AK", "AL", "AM", "AN"},
    "Q-KICH": {"Y", "Z", "AA", "AB"},
    "OC-UPVC": {"AH", "AI", "AJ", "AK", "AQ", "AR", "AT", "AU", "AX", "AY", "AZ", "BB"},
    "OC-ALUMINIUM": {"AH", "AI", "AJ", "AK", "AQ", "AR", "AT", "AU", "AX", "AY", "AZ", "BB"},
    "GLASS": {"B", "T", "V"},
}

DATA_START_ROW = {
    "Q-KOEM": 2,
    "Q-PROM": 2,
    "Q-GEN": 2,
    "Q-KICH": 2,
    "OC-UPVC": 3,
    "OC-ALUMINIUM": 3,
    "PLT MESH": 2,
    "HARDWARE": 2,
    "GLASS": 2,
    "GLASS RATE": 5,
}
