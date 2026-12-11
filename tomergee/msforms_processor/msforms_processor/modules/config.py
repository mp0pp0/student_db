import json
from pathlib import Path


def load_config(root: Path) -> tuple[dict[str, str], Path]:
    config_path = root / "config" / "config.json"
    with config_path.open("r", encoding="utf-8") as config_file:
        config = json.load(config_file)

    master_spreadsheet = config.get("master_spreadsheet", "")
    if not master_spreadsheet:
        raise ValueError("config.json must define 'master_spreadsheet'")

    master_path = (root / master_spreadsheet).resolve()
    if not master_path.is_file():
        raise ValueError(f"Configured master spreadsheet not found: {master_path}")

    forms_folder = config.get("forms_folder", "ms_forms_data")
    custom_folder = config.get("custom_folder", "custom_excel_data")
    processed_folder = config.get("processed_folder", "ms_forms_data_processed")
    return {
        "master_spreadsheet": str(master_path),
        "forms_folder": str((root / forms_folder).resolve()),
        "custom_folder": str((root / custom_folder).resolve()),
        "processed_folder": str((root / processed_folder).resolve()),
    }, config_path
