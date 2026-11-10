"""Safe workbook loading."""

from __future__ import annotations

import warnings
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook


def load_workbook_safe(
    path: Path,
    *,
    data_only: bool = False,
    read_only: bool = False,
) -> Workbook:
    """Load a workbook while silencing the known header/footer parse warning.

    openpyxl cannot parse some header/footer XML and warns that it will ignore
    it on save. The warning is noisy but does not affect cell data.
    """

    with warnings.catch_warnings():
        warnings.filterwarnings(
            "ignore", message="Cannot parse header or footer.*", category=UserWarning
        )
        return load_workbook(path, data_only=data_only, read_only=read_only)
