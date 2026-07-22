"""
Excel loading and cleanup utilities.
"""

import pandas as pd

from config import EXCEL_FILE, INVESTMENT_SHEET, JEWELLERY_SHEET


class WealthLoader:
    def __init__(self, file_path=EXCEL_FILE):
        self.file_path = file_path

    def load(self):
        if not self.file_path.exists():
            raise FileNotFoundError(f"Could not find Excel file: {self.file_path}")

        investment = self._read_sheet(INVESTMENT_SHEET)
        jewellery = self._read_sheet(JEWELLERY_SHEET)

        return {
            "investment": self._clean_investments(investment),
            # No longer read from the Excel "Trend" sheet - app.py's
            # build_payload() overwrites this with build_investment_trend()'s
            # output (computed from real MF/ULIP data) before it reaches
            # WealthCalculator. Kept as an empty-but-shaped placeholder here
            # only so WealthCalculator.trend_growth() (which checks
            # self.trend.empty first) doesn't KeyError for any caller that
            # uses WealthLoader().load() directly without that override.
            "trend": pd.DataFrame(columns=["Date", "Total"]),
            "jewellery": self._clean_jewellery(jewellery),
        }

    def _read_sheet(self, sheet_name):
        frame = pd.read_excel(self.file_path, sheet_name=sheet_name)
        frame.columns = frame.columns.astype(str).str.strip()
        return frame

    @staticmethod
    def _clean_investments(frame):
        frame = frame.copy()

        if "Platform" not in frame and "Bank" in frame:
            frame["Platform"] = frame["Bank"]

        number_columns = [
            "Rate of Interest",
            "Yearly Premium",
            "Sum Assured",
            "# of units",
            "NAV",
            "Current Value",
            "Principal",
        ]
        date_columns = ["Date of Investment", "Maturity Date"]

        for column in number_columns:
            if column in frame:
                frame[column] = pd.to_numeric(frame[column], errors="coerce").fillna(0)

        for column in date_columns:
            if column in frame:
                frame[column] = pd.to_datetime(frame[column], errors="coerce")

        for column in ["Type", "Platform", "Account of", "Life Insured"]:
            if column in frame:
                frame[column] = frame[column].fillna("Unspecified").astype(str).str.strip()

        return frame

    @staticmethod
    def _clean_jewellery(frame):
        frame = frame.copy()

        for column in ["Qty", "Weight", "Rate 2017", "Value 2017", "Rate Oct 2025", "Value Oct 2025", "Value Jun 2026"]:
            if column in frame:
                frame[column] = pd.to_numeric(frame[column], errors="coerce").fillna(0)

        for column in ["Item", "Type"]:
            if column in frame:
                frame[column] = frame[column].fillna("Unspecified").astype(str).str.strip()

        return frame
