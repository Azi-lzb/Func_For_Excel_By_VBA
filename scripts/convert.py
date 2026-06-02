from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
PAIRS = [
    ("bootstrap/vbaSync_utf8.txt", "bootstrap/vbaSync.bas"),
    ("VBA_Export/Modules/modPyRegex_utf8.txt", "VBA_Export/Modules/modPyRegex.bas"),
    ("VBA_Export/Modules/modPyText_utf8.txt", "VBA_Export/Modules/modPyText.bas"),
    ("VBA_Export/Modules/modPySet_utf8.txt", "VBA_Export/Modules/modPySet.bas"),
    ("VBA_Export/Modules/modPyLookup_utf8.txt", "VBA_Export/Modules/modPyLookup.bas"),
    ("VBA_Export/Modules/modPyUtility_utf8.txt", "VBA_Export/Modules/modPyUtility.bas"),
    ("VBA_Export/Modules/modPyEnterprise_utf8.txt", "VBA_Export/Modules/modPyEnterprise.bas"),
    ("VBA_Export/Modules/modPyModernCompat_utf8.txt", "VBA_Export/Modules/modPyModernCompat.bas"),
    ("VBA_Export/Modules/modPyHelp_utf8.txt", "VBA_Export/Modules/modPyHelp.bas"),
    ("VBA_Export/Documents/ThisWorkbook_utf8.txt", "VBA_Export/Documents/ThisWorkbook.cls"),
]


def normalize_crlf(content: str) -> str:
    return content.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")


for source_name, target_name in PAIRS:
    source_path = ROOT / source_name
    target_path = ROOT / target_name
    content = source_path.read_text(encoding="utf-8")
    target_path.parent.mkdir(parents=True, exist_ok=True)
    target_path.write_text(normalize_crlf(content), encoding="gbk", newline="")
    print(f"Successfully converted {source_name} to {target_name} (GBK, CRLF)")
