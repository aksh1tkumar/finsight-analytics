import pandas as pd
from pathlib import Path


def load_financial_data(file_path):
    """
    Load financial statements from Excel or CSV files.
    """

    path = Path(file_path)

    if not path.is_file():
        raise FileNotFoundError(
            f"File not found: {file_path}"
        )

    if path.suffix.lower() == ".xlsx":
        data = pd.read_excel(
            path, sheet_name=None, header=None
        )

    elif path.suffix.lower() == ".csv":
        data = {
            path.stem: pd.read_csv(path, header=None)
        }

    else:
        raise ValueError(
            "Only XLSX and CSV files are supported."
        )

    return data
