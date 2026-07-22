"""
Analytical transformations for the wealth dashboard.
"""

import pandas as pd


class WealthCalculator:
    def __init__(self, data):
        self.investments = data["investment"]
        self.trend = data["trend"]
        self.jewellery = data["jewellery"]

    def total_investments(self):
        return float(self.investments["Current Value"].sum())

    def total_jewellery(self):
        # "Value Current" is the live-priced figure (recomputed on every
        # dashboard build from the day's gold/silver price); "Value Jun 2026"
        # stays a fixed historical snapshot. Net worth should track the
        # live figure.
        column = "Value Current" if "Value Current" in self.jewellery.columns else "Value Jun 2026"
        return float(self.jewellery[column].sum())

    def total_net_worth(self):
        return self.total_investments() + self.total_jewellery()

    def investment_count(self):
        return int(len(self.investments))

    def jewellery_count(self):
        return int(len(self.jewellery))

    def jewellery_appreciation(self):
        base = float(self.jewellery["Value 2017"].sum())
        current = self.total_jewellery()
        if base == 0:
            return 0
        return (current - base) / base

    def trend_growth(self):
        if self.trend.empty or "Total" not in self.trend:
            return 0

        first = float(self.trend["Total"].iloc[0])
        last = float(self.trend["Total"].iloc[-1])
        if first == 0:
            return 0
        return (last - first) / first

    def top_investments(self, limit=10):
        return (
            self.investments.sort_values("Current Value", ascending=False)
            .head(limit)
            .reset_index(drop=True)
        )

    def upcoming_maturities(self, limit=10):
        today = pd.Timestamp.today().normalize()
        return (
            self.investments[self.investments["Maturity Date"].notna()]
            .assign(Days=lambda frame: (frame["Maturity Date"] - today).dt.days)
            .sort_values("Maturity Date")
            .head(limit)
            .reset_index(drop=True)
        )

    def summary(self):
        return {
            "netWorth": self.total_net_worth(),
            "investments": self.total_investments(),
            "jewellery": self.total_jewellery(),
            "investmentCount": self.investment_count(),
            "jewelleryCount": self.jewellery_count(),
            "jewelleryAppreciation": self.jewellery_appreciation(),
            "trendGrowth": self.trend_growth(),
        }
