
from __future__ import annotations

import argparse
import os
from dotenv import load_dotenv

load_dotenv(override=True)
import requests
import difflib
import json
import re
import sys
import textwrap
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
REPORTS_DIR = BASE_DIR / "reports"
REPORTS_DIR.mkdir(parents=True, exist_ok=True)

NAVY = "#17365D"
BLUE = "#3979B9"
PALE = "#F3F6FA"
DARK = "#253247"
GREY = "#687589"
WHITE = "#FFFFFF"

ALIASES: dict[str, list[str]] = {
    "date": ["date", "order date", "sales date", "transaction date", "created date", "timestamp", "invoice date", "purchase date"],
    "product": ["product", "product name", "item", "item name", "sku name", "service", "product title"],
    "category": ["category", "product category", "item category", "department", "segment", "product type"],
    "quantity": ["quantity", "qty", "units sold", "units", "sales quantity", "number sold", "units ordered"],
    "unit_price": ["unit price", "selling price", "price per unit", "unit selling price", "rate", "selling rate"],
    "revenue": [
    "revenue",
    "total revenue",
    "sales amount",
    "total sales",
    "order value",
    "turnover",
    "gross sales",
    "net sales",
    "total amount"
],

"region": [
    "region",
    "sales region",
    "territory",
    "city",
    "state",
    "branch",
    "market"
],
    "stock": ["stock", "stock quantity", "stock level", "inventory", "inventory quantity", "available stock", "on hand", "closing stock", "current stock"],
    "reorder_level": ["reorder level", "reorder_level", "minimum stock", "minimum stock level", "reorder point", "minimum quantity", "reorder quantity"],
    "spend": ["spend", "ad spend", "marketing spend", "advertising cost", "campaign cost", "amount spent", "ad cost", "budget spent"],
    "clicks": ["clicks", "total clicks", "ad clicks", "link clicks"],
    "impressions": ["impressions", "ad impressions", "views", "display count"],
    "conversions": ["conversions", "purchases", "orders generated", "total conversions", "results"],
    "campaign": ["campaign", "campaign name", "ad campaign", "ad set", "promotion"],
    "leads": ["leads", "total leads", "generated leads", "enquiries", "inquiries"],
    "profit": ["profit", "net profit", "gross profit", "profit amount"],
    "cost": ["cost", "unit cost", "purchase cost", "cost price", "expense", "expenses"],
    "customer": ["customer", "customer name", "client", "buyer", "account name"],
}

ID_PATTERN = re.compile(
    r"(^id$|_id$|^sku$|^code$|^zip$|^postal|^phone|^email|invoice_number|order_number)",
    re.I
)


def normalize_name(value: Any) -> str:
    return re.sub(
        r"[^a-z0-9]+",
        "_",
        str(value).strip().lower()
    ).strip("_")



def read_input(
    path: Path,
    sheet: str | None = None,
    all_sheets: bool = False
) -> tuple[pd.DataFrame, str] | dict[str, tuple[pd.DataFrame, str]]:

    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")

    if path.stat().st_size == 0:
        raise ValueError(f"The input file '{path.name}' is empty.")

    ext = path.suffix.lower()

    def prepare_dataframe(df: pd.DataFrame) -> pd.DataFrame:
        df = df.dropna(how="all").copy()

        if df.empty:
            raise ValueError("The sheet contains no data rows.")

        df.columns = [
            str(c).strip() if str(c).strip() else f"Column_{i+1}"
            for i, c in enumerate(df.columns)
        ]

        seen: dict[str, int] = {}
        new_cols = []

        for col in df.columns:
            seen[col] = seen.get(col, 0) + 1
            new_cols.append(
                col if seen[col] == 1 else f"{col}_{seen[col]}"
            )

        df.columns = new_cols

        if len(df.columns) < 1:
            raise ValueError("No columns were found in the input file.")

        return df

    if ext in {".xlsx", ".xlsm", ".xls"}:

        try:
            book = pd.ExcelFile(path)

            if all_sheets and sheet is not None:
                raise ValueError(
                    "Choose either one sheet or all sheets, not both."
                )

            if all_sheets:
                results = {}

                for sheet_name in book.sheet_names:
                    df = pd.read_excel(
                        book,
                        sheet_name=sheet_name
                    )
                    if df.dropna(how="all").empty:
                        continue
                    

                    df = prepare_dataframe(df)

                    results[sheet_name] = (
                        df,
                        f"Excel sheet: {sheet_name}"
                    )

                if not results:
                    raise ValueError(
                        "No sheets were found in the workbook."
                    )

                return results

            selected = sheet or book.sheet_names[0]

            if selected not in book.sheet_names:
                raise ValueError(
                    f"Sheet '{selected}' not found. "
                    f"Available sheets: {', '.join(book.sheet_names)}"
                )

            df = pd.read_excel(
                book,
                sheet_name=selected
            )

            source_detail = f"Excel sheet: {selected}"

        except ImportError as exc:
            if ext == ".xls":
                raise ValueError(
                    "Reading .xls files requires xlrd. "
                    "Install it with: pip install xlrd"
                ) from exc
            raise

    elif ext in {".csv", ".tsv", ".txt"}:

        df = None
        errors = []

        for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                if ext == ".tsv":
                    candidate = pd.read_csv(
                        path,
                        sep="\t",
                        encoding=encoding
                    )
                else:
                    candidate = pd.read_csv(
                        path,
                        sep=None,
                        engine="python",
                        encoding=encoding
                    )

                df = candidate
                break

            except Exception as exc:
                errors.append(str(exc))

        if df is None:
            raise ValueError(
                "Could not read delimited file. "
                f"Last error: {errors[-1] if errors else 'unknown'}"
            )

        source_detail = "Delimited text file"

    elif ext == ".json":

        try:
            df = pd.read_json(path)

        except ValueError:
            with path.open("r", encoding="utf-8-sig") as handle:
                raw = json.load(handle)

            if isinstance(raw, (list, dict)):
                df = pd.json_normalize(raw)
            else:
                raise ValueError(
                    "JSON must contain an object or a list of records."
                )

        source_detail = "JSON file"

    else:
        raise ValueError(
            "Supported input formats: .csv, .tsv, .txt, "
            ".xlsx, .xls, .xlsm and .json"
        )

    df = prepare_dataframe(df)

    return df, source_detail


def recognize_columns(
    df: pd.DataFrame
) -> tuple[dict[str, str], list[str]]:

    found: dict[str, str] = {}
    notes: list[str] = []

    normalized = {
        normalize_name(col): col
        for col in df.columns
    }

    used: set[str] = set()

    for standard, aliases in ALIASES.items():

        exact = [normalize_name(a) for a in aliases]

        match = next(
            (
                normalized[a]
                for a in exact
                if a in normalized and normalized[a] not in used
            ),
            None
        )

        if match:
            found[standard] = match
            used.add(match)
            continue

        candidates = []

        for col in df.columns:
            key = normalize_name(col)

            if col in used or len(key) < 5:
                continue

            score = max(
                (
                    difflib.SequenceMatcher(
                        None,
                        key,
                        alias
                    ).ratio()
                    for alias in exact
                    if len(alias) >= 5
                ),
                default=0
            )

            if score >= 0.90:
                candidates.append((score, col))

        if candidates:
            candidates.sort(reverse=True)

            if (
                len(candidates) == 1
                or candidates[0][0] - candidates[1][0] >= 0.04
            ):
                found[standard] = candidates[0][1]
                used.add(candidates[0][1])

                notes.append(
                    f"Column '{candidates[0][1]}' was matched "
                    f"to '{standard}' using a close name match."
                )

    return found, notes


def clean_data(
    df: pd.DataFrame,
    columns: dict[str, str]
) -> tuple[pd.DataFrame, list[str]]:

    out = df.copy()
    notes: list[str] = []

    numeric_keys = [
        "quantity", "unit_price", "revenue", "stock",
        "reorder_level", "spend", "clicks", "impressions",
        "conversions", "leads", "profit", "cost"
    ]

    for key in numeric_keys:
        col = columns.get(key)

        if not col:
            continue

        original_nonempty = out[col].notna().sum()
        text = out[col].astype(str).str.strip()

        negative = text.str.match(r"^\(.*\)$")

        text = (
            text.str.replace(r"[₹$€£¥,%\s]", "", regex=True)
            .str.replace(",", "", regex=False)
        )

        text = text.str.replace(r"[()]", "", regex=True)

        numeric = pd.to_numeric(text, errors="coerce")
        numeric.loc[negative] = -numeric.loc[negative].abs()

        out[col] = numeric
        converted = numeric.notna().sum()

        if original_nonempty and converted < original_nonempty:
            notes.append(
                f"'{col}': {original_nonempty-converted} "
                "non-empty value(s) could not be read as numbers "
                "and were treated as missing."
            )

    date_col = columns.get("date")

    if date_col:
        before = out[date_col].notna().sum()

        out[date_col] = pd.to_datetime(
            out[date_col],
            errors="coerce",
            format="mixed",
            dayfirst=False
        )

        after = out[date_col].notna().sum()

        if before > after:
            notes.append(
                f"'{date_col}': {before-after} date value(s) "
                "could not be interpreted."
            )

    return out, notes


def classify_dataset(columns: dict[str, str]) -> str:

    marketing_signal = (
        "spend" in columns
        and any(
            k in columns
            for k in (
                "clicks",
                "impressions",
                "conversions",
                "campaign",
                "leads"
            )
        )
    )

    if marketing_signal:
        return "Marketing"

    inventory_signal = (
        "stock" in columns
        or (
            "quantity" in columns
            and "unit_price" not in columns
            and "revenue" not in columns
        )
    )

    if inventory_signal:
        return "Inventory"

    sales_signal = (
        "revenue" in columns
        or (
            "quantity" in columns
            and "unit_price" in columns
        )
    )

    if sales_signal:
        return "Sales"

    return "General Business"



def fmt_money(value: float) -> str:
    return f"₹{value:,.2f}"


def safe_sum(series: pd.Series) -> float:
    return (
        float(series.sum(min_count=1))
        if series.notna().any()
        else 0.0
    )


def analyze(
    df: pd.DataFrame,
    columns: dict[str, str],
    kind: str
) -> dict[str, Any]:

    metrics: list[tuple[str, str]] = []
    findings: list[str] = []
    charts: list[tuple[str, pd.Series, str]] = []
    quality: list[dict[str, Any]] = []
    inventory_status: list[dict[str, Any]] = []
    recommendations: list[str] = []

    def metric(label: str, value: Any) -> None:
        metrics.append((label, str(value)))

    if kind == "Sales":

        qty = columns.get("quantity")
        price = columns.get("unit_price")
        revenue = columns.get("revenue")

        work = df.copy()

        if not revenue and qty and price:
            work["_calculated_revenue"] = (
                work[qty] * work[price]
            )

            revenue = "_calculated_revenue"

            findings.append(
                "Revenue was calculated as quantity multiplied "
                "by unit price because no total-revenue column "
                "was identified."
            )

        if not revenue:
            raise ValueError(
                "Sales-like data was detected, but no usable "
                "revenue field or quantity-plus-unit-price "
                "combination was found."
            )

        rev = work[revenue].dropna()

        if rev.empty:
            raise ValueError(
                "A revenue field was identified, but it contains "
                "no usable numeric values."
            )

        total = safe_sum(rev)

        metric("Total Revenue", fmt_money(total))
        metric(
            "Average Revenue per Record",
            fmt_money(float(rev.mean()))
        )
        metric("Records Analysed", f"{len(work):,}")

        if qty:
            metric(
                "Total Quantity",
                f"{safe_sum(work[qty]):,.2f}"
            )

        if "profit" in columns:
            profit_total = safe_sum(work[columns["profit"]])

            metric("Total Profit", fmt_money(profit_total))

            if total:
                metric(
                    "Profit Margin",
                    f"{profit_total/total*100:.2f}%"
                )

        group_col = (
            columns.get("product")
            or columns.get("category")
        )

        if group_col:
            grouped = (
                work.groupby(group_col, dropna=False)[revenue]
                .sum(min_count=1)
                .dropna()
                .sort_values(ascending=False)
            )

            if not grouped.empty:
                metric(
                    "Top Revenue Contributor",
                    str(grouped.index[0])
                )

                charts.append(
                    (
                        f"Revenue by {group_col}",
                        grouped.head(12),
                        "Revenue (₹)"
                    )
                )

                findings.append(
                    f"'{grouped.index[0]}' generated the highest "
                    f"recorded revenue "
                    f"({fmt_money(float(grouped.iloc[0]))})."
                )

                if len(grouped) > 1:
                    findings.append(
                        f"'{grouped.index[-1]}' generated the "
                        "lowest recorded revenue "
                        f"({fmt_money(float(grouped.iloc[-1]))}); "
                        "check whether this reflects low demand, "
                        "limited availability or a short selling period."
                    )

        region = columns.get("region")

        if region:
            grouped = (
                work.groupby(region, dropna=False)[revenue]
                .sum(min_count=1)
                .dropna()
                .sort_values(ascending=False)
            )

            if not grouped.empty:
                metric("Top Region", str(grouped.index[0]))

                if total > 0:
                    findings.append(
                        f"'{grouped.index[0]}' contributed "
                        f"{grouped.iloc[0]/total*100:.1f}% "
                        "of recorded revenue."
                    )

                if len(charts) < 2:
                    charts.append(
                        (
                            f"Revenue by {region}",
                            grouped.head(12),
                            "Revenue (₹)"
                        )
                    )

        date_col = columns.get("date")

        if date_col and work[date_col].notna().any():
            dated = work.dropna(subset=[date_col]).copy()

            dated["_month"] = (
                dated[date_col].dt.to_period("M").astype(str)
            )

            monthly = (
                dated.groupby("_month")[revenue]
                .sum(min_count=1)
                .dropna()
                .sort_index()
            )

            if len(monthly) >= 2:
                charts.append(
                    ("Revenue by Month", monthly, "Revenue (₹)")
                )

                best = monthly.idxmax()

                findings.append(
                    f"{best} was the strongest month in the "
                    f"supplied data "
                    f"({fmt_money(float(monthly.max()))}). "
                    "This is a comparison of the provided period, "
                    "not a forecast."
                )
                
        if total > 0:
            recommendations.append(
                "Review revenue performance across products, "
                "categories and regions to identify areas "
                "contributing most to overall sales."
            )

        if "profit" not in columns:
            recommendations.append(
                "Include profit or cost data in future reports "
                "to enable profitability and margin analysis, "
                "not just revenue comparisons."
            )

    elif kind == "Inventory":

        stock = (
            columns.get("stock")
            or columns.get("quantity")
        )

        if not stock:
            raise ValueError(
                "Inventory-like data was detected, but no stock "
                "or quantity field was identified."
            )

        values = df[stock].dropna()

        if values.empty:
            raise ValueError(
                "The identified stock field contains no usable "
                "numeric values."
            )

        metric(
            "Total Stock Units",
            f"{safe_sum(values):,.2f}"
        )

        metric(
            "Average Stock per Record",
            f"{float(values.mean()):,.2f}"
        )

        metric("Records Analysed", f"{len(df):,}")

        item = (
            columns.get("product")
            or columns.get("category")
        )

        reorder = columns.get("reorder_level")

        # Reorder-level analysis
        if reorder:

            check = df[[stock, reorder]].copy()

            item_names = (
                df[item].fillna("Unknown").astype(str)
                if item else
                pd.Series(
                    [f"Record {i + 1}" for i in range(len(df))],
                    index=df.index
                )
            )

            check["Product"] = item_names
            check = check.dropna(subset=[stock, reorder])

            check["Status"] = np.where(
                check[stock] <= check[reorder],
                "Restock Required",
                "Sufficient Stock"
            )

            for _, row in check.iterrows():
                inventory_status.append({
                    "Product": row["Product"],
                    "Current Stock": row[stock],
                    "Reorder Level": row[reorder],
                    "Status": row["Status"]
                })

            restock_count = int(
                (check["Status"] == "Restock Required").sum()
            )

            sufficient_count = int(
                (check["Status"] == "Sufficient Stock").sum()
            )

            metric(
                "Products Requiring Restock",
                restock_count
            )

            metric(
                "Products with Sufficient Stock",
                sufficient_count
            )

            if restock_count:
                findings.append(
                    f"{restock_count} product record(s) are at "
                    "or below their reorder levels and require "
                    "a stock review."
                )

                recommendations.append(
                    f"Review and prioritise replenishment for "
                    f"the {restock_count} product record(s) "
                    "at or below their reorder levels."
                )

                for _, row in check[
                    check["Status"] == "Restock Required"
                ].iterrows():
                    findings.append(
                        f"'{row['Product']}' has {row[stock]:,.0f} "
                        f"units in stock, at or below its reorder "
                        f"level of {row[reorder]:,.0f} units."
                    )
            else:
                findings.append(
                    "No products are currently at or below "
                    "their recorded reorder levels."
                )
                recommendations.append(
                    "Continue monitoring stock levels and "
                    "review reorder thresholds periodically."
                )

            missing_thresholds = int(
                df[reorder].isna().sum()
            )

            if missing_thresholds:
                findings.append(
                    f"{missing_thresholds} record(s) have no "
                    "usable reorder level and were excluded "
                    "from the restock comparison."
                )
                recommendations.append(
                    "Complete missing reorder-level information "
                    "so stock replenishment can be assessed "
                    "for every product."
                )

        else:
            findings.append(
                "No reorder-level column was identified. "
                "Restock status could not be calculated. "
                "Add a reorder level or minimum stock column "
                "to enable this analysis."
            )

        if item:
            grouped = (
                df.groupby(item, dropna=False)[stock]
                .sum(min_count=1)
                .dropna()
                .sort_values(ascending=False)
            )

            if not grouped.empty:
                metric(
                    "Highest Stock Item",
                    str(grouped.index[0])
                )

                metric(
                    "Lowest Stock Item",
                    str(grouped.index[-1])
                )

                charts.append(
                    (
                        f"Stock by {item}",
                        grouped.head(12),
                        "Stock units"
                    )
                )

                findings.append(
                    f"'{grouped.index[-1]}' has the lowest "
                    f"recorded stock "
                    f"({grouped.iloc[-1]:,.0f} units)."
                )

                if len(grouped) > 1:
                    findings.append(
                        f"'{grouped.index[0]}' has the highest "
                        f"recorded stock "
                        f"({grouped.iloc[0]:,.0f} units). "
                        "Consider checking stock movement before "
                        "treating this as excess inventory."
                    )

        if (values < 0).any():
            findings.append(
                "Negative stock values were found. Check whether "
                "these represent backorders, adjustments or "
                "data-entry errors."
            )

    elif kind == "Marketing":

        spend = columns.get("spend")

        if spend:
            total_spend = safe_sum(df[spend])
            metric(
                "Total Marketing Spend",
                fmt_money(total_spend)
            )
        else:
            total_spend = 0.0

        metric("Campaign Records", f"{len(df):,}")

        clicks = columns.get("clicks")
        impressions = columns.get("impressions")
        conversions = columns.get("conversions")
        leads = columns.get("leads")
        revenue = columns.get("revenue")

        click_total = (
            safe_sum(df[clicks])
            if clicks else 0.0
        )

        if clicks:
            metric("Total Clicks", f"{click_total:,.0f}")

        if impressions:
            impression_total = safe_sum(df[impressions])

            metric(
                "Total Impressions",
                f"{impression_total:,.0f}"
            )

            if clicks and impression_total > 0:
                metric(
                    "Click-through Rate",
                    f"{click_total/impression_total*100:.2f}%"
                )

        if conversions:
            conversion_total = safe_sum(df[conversions])

            metric(
                "Total Conversions",
                f"{conversion_total:,.0f}"
            )

            if clicks and click_total > 0:
                metric(
                    "Conversion Rate",
                    f"{conversion_total/click_total*100:.2f}%"
                )

        if leads:
            metric(
                "Total Leads",
                f"{safe_sum(df[leads]):,.0f}"
            )

        if spend and clicks and click_total > 0:
            metric(
                "Cost per Click",
                fmt_money(total_spend/click_total)
            )

        if spend and revenue and total_spend > 0:
            roas = safe_sum(df[revenue])/total_spend

            metric(
                "Return on Ad Spend",
                f"{roas:.2f}x"
            )

        campaign = (
            columns.get("campaign")
            or columns.get("product")
            or columns.get("category")
        )

        if campaign and spend:
            grouped = (
                df.groupby(campaign, dropna=False)[spend]
                .sum(min_count=1)
                .dropna()
                .sort_values(ascending=False)
            )

            if not grouped.empty:
                charts.append(
                    (
                        f"Spend by {campaign}",
                        grouped.head(12),
                        "Spend (₹)"
                    )
                )

                findings.append(
                    f"'{grouped.index[0]}' had the highest "
                    f"recorded spend "
                    f"({fmt_money(float(grouped.iloc[0]))}). "
                    "High spend alone does not indicate strong "
                    "performance; compare it with conversions "
                    "or revenue where available."
                )

        if impressions and clicks and safe_sum(df[impressions]) > 0:
            ctr = (
                click_total / safe_sum(df[impressions]) * 100
            )

            findings.append(
                f"The overall click-through rate across the "
                f"supplied rows was {ctr:.2f}%. Compare it with "
                "the relevant channel and campaign benchmark "
                "before judging performance."
            )

        if spend and clicks and click_total > 0:
            recommendations.append(
                "Review cost per click across campaigns and "
                "prioritise cost-effective campaigns while "
                "checking lead and conversion quality."
            )

        if spend and revenue and total_spend > 0:
            if roas < 1:
                recommendations.append(
                    "Review campaign costs, targeting and "
                    "conversion performance because recorded "
                    "revenue is below marketing spend."
                )
            else:
                recommendations.append(
                    "Continue monitoring return on ad spend "
                    "and compare campaign-level results before "
                    "increasing marketing budgets."
                )

        if impressions and clicks and safe_sum(df[impressions]) > 0:
            recommendations.append(
                "Compare click-through rates with relevant "
                "channel benchmarks before changing campaign "
                "creative or targeting."
            )

    
    else:

        metric("Records Analysed", f"{len(df):,}")
        metric("Columns Identified", str(len(df.columns)))

        numeric = df.select_dtypes(
            include=np.number
        ).columns.tolist()

        # Exclude identifier columns from business calculations
        business_numeric = [
            col for col in numeric
            if not ID_PATTERN.search(normalize_name(col))
        ]

        metric("Numeric Fields", str(len(business_numeric)))

        for col in business_numeric[:6]:
            vals = df[col].dropna()

            if not vals.empty:
                metric(
                    f"{col} Total",
                    f"{safe_sum(vals):,.2f}"
                )

                metric(
                    f"{col} Average",
                    f"{float(vals.mean()):,.2f}"
                )

        # Flag ambiguous column names instead of guessing their meaning
        for col in df.columns:
            normalized = normalize_name(col)

            if normalized == "amount":
                findings.append(
                    f"'{col}' is ambiguous. It could represent "
                    "revenue, cost or another monetary value. "
                    "Confirm its meaning before using it for "
                    "financial analysis."
                )

            elif normalized == "location":
                findings.append(
                    f"'{col}' is ambiguous. It could represent "
                    "a city, branch or another location type. "
                    "It was not automatically treated as a "
                    "sales region."
                )

        if business_numeric:
            num_col = business_numeric[0]

            ambiguous_numeric = any(
                normalize_name(col) in ("amount", "value")
                for col in business_numeric
            )

            possible_groups = [
                c for c in df.columns
                if c not in numeric
                and not ID_PATTERN.search(normalize_name(c))
                and 1 < df[c].nunique(dropna=True)
                <= min(30, len(df)-1)
            ]

            if possible_groups and not ambiguous_numeric:
                group_col = max(
                    possible_groups,
                    key=lambda c: df[c].nunique(dropna=True)
                )

                grouped = (
                    df.groupby(group_col, dropna=False)[num_col]
                    .sum(min_count=1)
                    .dropna()
                    .sort_values(ascending=False)
                )

                if not grouped.empty:
                    charts.append(
                        (
                            f"{num_col} by {group_col}",
                            grouped.head(12),
                            num_col
                        )
                    )

                    findings.append(
                        f"'{grouped.index[0]}' had the highest "
                        f"total for '{num_col}' "
                        f"({grouped.iloc[0]:,.2f}). "
                        "This is a descriptive comparison, "
                        "not a causal explanation."
                    )
                    recommendations.append(
                        f"Investigate why '{grouped.index[0]}' "
                        f"has the highest recorded '{num_col}' "
                        "total and compare it with other groups "
                        "before making operational decisions."
                    )
        if not business_numeric:
            recommendations.append(
                "Include clearly labelled numeric business "
                "fields to enable meaningful quantitative analysis."
            )

        if any(
            normalize_name(col) in ("amount", "value")
            for col in business_numeric
        ):
            recommendations.append(
                "Clarify the meaning and unit of ambiguous "
                "numeric fields such as Amount or Value before "
                "using them for financial decisions."
            )

    # Shared data-quality analysis

    missing_by_col = df.isna().sum()
    duplicate_rows = int(df.duplicated().sum())

    metric(
        "Missing Cells",
        f"{int(missing_by_col.sum()):,}"
    )

    metric(
        "Duplicate Rows",
        f"{duplicate_rows:,}"
    )

    metric(
        "Columns with Missing Values",
        f"{int((missing_by_col > 0).sum()):,}"
    )

    if missing_by_col.sum() == 0:
        quality.append({
            "Check": "Missing values",
            "Column": "All columns",
            "Count": 0,
            "Detail": "No missing values detected."
        })
    else:
        for col, count in missing_by_col[missing_by_col > 0].items():
            quality.append({
                "Check": "Missing values",
                "Column": str(col),
                "Count": int(count),
                "Detail": (
                    f"{count} missing value(s) out of {len(df)} "
                    f"rows ({count/len(df)*100:.1f}%)."
                )
            })

    if duplicate_rows:
        quality.append({
            "Check": "Duplicate rows",
            "Column": "All columns",
            "Count": duplicate_rows,
            "Detail": (
                "Rows identical across all columns. Confirm "
                "whether these are accidental duplicates "
                "before removing them."
            )
        })

        findings.append(
            f"{duplicate_rows} exact duplicate row(s) were "
            "detected. They were not automatically deleted."
        )
    else:
        quality.append({
            "Check": "Duplicate rows",
            "Column": "All columns",
            "Count": 0,
            "Detail": "No duplicate rows detected."
        })


    if missing_by_col.sum():
        worst = missing_by_col.idxmax()

        findings.append(
            f"'{worst}' has the most missing values "
            f"({int(missing_by_col.max())}). Review this field "
            "before relying on analyses that use it."
        )

    if not findings:
        findings.append(
            "The report contains descriptive summaries only. "
            "No additional business interpretation was generated "
            "because the available fields did not support it."
        )

    numeric_columns = df.select_dtypes(include=np.number).columns
    negative_total = 0

    for col in numeric_columns:
        negatives = int((df[col] < 0).sum())
        negative_total += negatives

        if negatives:
            quality.append({
                "Check": "Negative numeric values",
                "Column": str(col),
                "Count": negatives,
                "Detail": (
                    "Negative values may be valid (for example "
                    "refunds or adjustments); verify their meaning."
                )
            })

    if len(numeric_columns) > 0 and negative_total == 0:
        quality.append({
            "Check": "Negative numeric values",
            "Column": "All numeric columns",
            "Count": 0,
            "Detail": "No negative numeric values detected."
        })
    executive_summary = (
        f"The dataset contains {len(df):,} records "
        f"across {len(df.columns)} columns. "
        f"The analysis classified it as {kind}. "
        f"{len(findings)} observations were generated, "
        f"with {len(quality)} data-quality issue(s) recorded."
    )

    return {
        "metrics": metrics,
        "findings": findings,
        "charts": charts,
        "quality": quality,
        "inventory_status": inventory_status,
        "executive_summary": executive_summary,
        "recommendations": recommendations
    }


def save_charts(
    charts: list[tuple[str, pd.Series, str]],
    out_dir: Path
) -> list[Path]:

    paths: list[Path] = []

    for i, (title, series, xlabel) in enumerate(charts, start=1):

        if series is None or series.empty:
            continue

        path = out_dir / f"chart_{i}.png"
        ordered = series.sort_values(ascending=True)

        fig, ax = plt.subplots(figsize=(9, 4.5))

        ax.barh(
            [textwrap.fill(str(x), 25) for x in ordered.index],
            ordered.values,
            color=BLUE
        )

        ax.set_title(
            title,
            loc="left",
            color=NAVY,
            fontweight="bold",
            pad=12
        )

        ax.set_xlabel(xlabel, color=GREY)
        ax.grid(axis="x", alpha=0.25)
        ax.set_axisbelow(True)

        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_visible(False)

        fig.tight_layout()
        fig.savefig(path, dpi=160, bbox_inches="tight")
        plt.close(fig)

        paths.append(path)

    return paths


def format_excel(
    path: Path,
    chart_paths: list[Path],
    analysis: dict[str, Any]
) -> None:

    wb = load_workbook(path)

    header_fill = PatternFill(
        "solid",
        fgColor="17365D"
    )

    header_font = Font(
        color="FFFFFF",
        bold=True
    )

    thin = Side(
        style="thin",
        color="DCE3EC"
    )

    for ws in wb.worksheets:

        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False

        if ws.max_row >= 1 and ws.max_column >= 1:
            ws.auto_filter.ref = ws.dimensions

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

        body_alignment = Alignment(
            vertical="top",
            wrap_text=True
        )
        body_border = Border(bottom=thin)

        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = body_alignment
                cell.border = body_border

        for col_cells in ws.columns:
            max_len = max(
                (
                    len(str(c.value))
                    if c.value is not None else 0
                )
                for c in col_cells
            )

            ws.column_dimensions[
                get_column_letter(col_cells[0].column)
            ].width = min(
                max(max_len + 3, 13),
                48
            )
    
    ai_sections = [
        ("Executive Summary", "executive_summary", "Summary"),
        ("Business Insights", "business_insights", "Insight"),
        ("Recommendations", "recommendations", "Recommendation"),
        ("Risks", "risks", "Risk"),
        ("Anomaly Explanations", "anomaly_explanations", "Explanation"),
        ("Limitations", "limitations", "Limitation")
    ]

    for sheet_name, data_key, column_title in ai_sections:

        content = analysis.get(data_key, [])

        if isinstance(content, str):
            content = [content] if content.strip() else []

        if not content:
            continue

        ws = wb.create_sheet(sheet_name)
        ws.sheet_view.showGridLines = False

        ws.append([sheet_name.upper()])
        ws.merge_cells("A1:B1")

        ws["A1"].fill = header_fill
        ws["A1"].font = Font(
            color="FFFFFF",
            bold=True,
            size=14
        )
        ws["A1"].alignment = Alignment(
            horizontal="center",
            vertical="center"
        )
        ws.row_dimensions[1].height = 30

        ws.append([""])
        ws.append(["No.", column_title])

        for cell in ws[3]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

        for i, item in enumerate(content, start=1):
            ws.append([i, item])

            ws.cell(i + 3, 1).alignment = Alignment(
                horizontal="center",
                vertical="top"
            )

            ws.cell(i + 3, 2).alignment = Alignment(
                vertical="top",
                wrap_text=True
            )

            ws.row_dimensions[i + 3].height = 42

        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 90
        ws.freeze_panes = "A4"


    summary = wb["Business Summary"]

    if chart_paths:
        summary["D1"] = "PERFORMANCE CHARTS"
        summary["D1"].font = Font(
            bold=True,
            color="17365D",
            size=14
        )

        row = 3

        for chart_path in chart_paths:
            img = ExcelImage(str(chart_path))
            img.width = 560
            img.height = 280

            summary.add_image(img, f"D{row}")
            row += 19

    wb.save(path)


def generate_pdf(
    source_name: str,
    kind: str,
    analysis: dict[str, Any],
    chart_paths: list[Path],
    path: Path
) -> None:

    page_width = 11.7
    page_height = 8.3

    def create_page():
        fig = plt.figure(
            figsize=(page_width, page_height)
        )

        fig.patch.set_facecolor(PALE)

        fig.add_artist(
            plt.Rectangle(
                (0, .975),
                1,
                .025,
                transform=fig.transFigure,
                color=NAVY
            )
        )

        return fig

    def add_footer(fig, page_label="Automated Business Reporting System"):
        fig.add_artist(
            plt.Line2D(
                [.07, .93],
                [.065, .065],
                transform=fig.transFigure,
                color="#DCE3EC"
            )
        )

        fig.text(
            .07,
            .035,
            page_label,
            fontsize=7,
            color=GREY
        )

    with PdfPages(path) as pdf:

        fig = create_page()

        fig.text(
            .07, .93,
            "BUSINESS PERFORMANCE REPORT",
            fontsize=9,
            color=BLUE,
            weight="bold"
        )

        fig.text(
            .07, .875,
            f"{kind} Analysis",
            fontsize=23,
            color=NAVY,
            weight="bold"
        )

        fig.text(
            .07, .84,
            f"Source: {source_name}   |   "
            f"Generated: {pd.Timestamp.now():%d %b %Y}",
            fontsize=8.5,
            color=GREY
        )

        fig.add_artist(
            plt.Line2D(
                [.07, .93],
                [.81, .81],
                transform=fig.transFigure,
                color="#DCE3EC"
            )
        )

        metrics = analysis["metrics"][:4]
        positions = [.07, .29, .51, .73]

        for i, (label, value) in enumerate(metrics):

            x = positions[i]

            fig.add_artist(
                plt.Rectangle(
                    (x, .64),
                    .19,
                    .13,
                    transform=fig.transFigure,
                    facecolor=WHITE,
                    edgecolor="#DCE3EC"
                )
            )

            fig.text(
                x + .012,
                .735,
                textwrap.fill(label.upper(), width=23),
                fontsize=7,
                color=GREY,
                weight="bold",
                va="top"
            )

            fig.text(
                x + .012,
                .675,
                textwrap.fill(str(value), width=22),
                fontsize=10,
                color=NAVY,
                weight="bold",
                va="center"
            )

        fig.text(
            .07, .56,
            "REPORT OVERVIEW",
            fontsize=11,
            color=NAVY,
            weight="bold"
        )

        fig.text(
            .07, .51,
            f"Dataset type: {kind}",
            fontsize=10,
            color=DARK
        )

        fig.text(
            .07, .47,
            f"Records analysed: "
            f"{dict(analysis['metrics']).get('Records Analysed', 'Not available')}",
            fontsize=10,
            color=DARK
        )

        fig.text(
            .07, .43,
            f"Charts generated: {len(chart_paths)}",
            fontsize=10,
            color=DARK
        )

        fig.text(
            .07, .34,
            "This report presents automated analysis of the "
            "provided dataset. Review the detailed observations "
            "and data-quality information before making "
            "business decisions.",
            fontsize=9,
            color=GREY,
            wrap=True
        )

        add_footer(fig)
        pdf.savefig(fig)
        plt.close(fig)

        findings = analysis.get("findings", [])

        if findings:

            fig = create_page()

            fig.text(
                .07, .92,
                "BUSINESS OBSERVATIONS",
                fontsize=16,
                color=NAVY,
                weight="bold"
            )

            y = .83
            line_height = .022

            for index, finding in enumerate(findings, start=1):

                wrapped = textwrap.fill(
                    f"{index}. {finding}",
                    width=115
                )

                line_count = wrapped.count("\n") + 1

                required_space = (
                    line_count * line_height + .035
                )

                if y - required_space < .11:

                    add_footer(fig)
                    pdf.savefig(fig)
                    plt.close(fig)

                    fig = create_page()

                    fig.text(
                        .07, .92,
                        "BUSINESS OBSERVATIONS (CONTINUED)",
                        fontsize=16,
                        color=NAVY,
                        weight="bold"
                    )

                    y = .83

                fig.text(
                    .09,
                    y,
                    wrapped,
                    fontsize=9,
                    color=DARK,
                    va="top",
                    linespacing=1.4
                )

                y -= required_space

            add_footer(fig)
            pdf.savefig(fig)
            plt.close(fig)

        for idx, chart_path in enumerate(chart_paths, start=1):

            fig = create_page()

            fig.text(
                .07, .93,
                f"PERFORMANCE ANALYSIS | CHART {idx}",
                fontsize=12,
                color=NAVY,
                weight="bold"
            )

            ax = fig.add_axes([.07, .13, .86, .72])
            image = plt.imread(chart_path)

            ax.imshow(image)
            ax.axis("off")

            add_footer(fig)
            
            pdf.savefig(fig)
            plt.close(fig)

        # AI-GENERATED REPORT SECTIONS

        ai_sections = [
            ("EXECUTIVE SUMMARY", "executive_summary"),
            ("BUSINESS INSIGHTS", "business_insights"),
            ("RECOMMENDATIONS", "recommendations"),
            ("BUSINESS RISKS", "risks"),
            ("ANOMALY EXPLANATIONS", "anomaly_explanations"),
            ("DATA LIMITATIONS", "limitations")
        ]

        for section_title, data_key in ai_sections:

            content = analysis.get(data_key, [])

            if isinstance(content, str):
                content = [content] if content.strip() else []

            if not content:
                continue

            fig = create_page()

            fig.text(
                .07, .92,
                section_title,
                fontsize=16,
                color=NAVY,
                weight="bold"
            )

            y = .83

            for index, item in enumerate(content, start=1):

                if not isinstance(item, str):
                    continue

                if data_key == "executive_summary":
                    display_text = item
                else:
                    display_text = f"{index}. {item}"

                wrapped = textwrap.fill(
                    display_text,
                    width=115
                )

                line_count = wrapped.count("\n") + 1

                required_space = (
                    line_count * .025 + .04
                )

                if y - required_space < .11:

                    add_footer(fig)
                    pdf.savefig(fig)
                    plt.close(fig)

                    fig = create_page()

                    fig.text(
                        .07, .92,
                        f"{section_title} (CONTINUED)",
                        fontsize=16,
                        color=NAVY,
                        weight="bold"
                    )

                    y = .83

                fig.text(
                    .09,
                    y,
                    wrapped,
                    fontsize=9,
                    color=DARK,
                    va="top",
                    linespacing=1.4
                )

                y -= required_space

            add_footer(fig)
            pdf.savefig(fig)
            plt.close(fig)

        


def choose_input(cli_path: Path | None) -> Path:

    if cli_path:
        candidate = cli_path.expanduser()

        if not candidate.is_absolute():
            candidate = (Path.cwd() / candidate).resolve()

            if not candidate.exists():
                candidate = (BASE_DIR / cli_path).resolve()

        return candidate

    if not DATA_DIR.exists():
        raise FileNotFoundError(
            f"Create the data folder first: {DATA_DIR}"
        )

    supported = {
        ".csv", ".tsv", ".txt",
        ".xlsx", ".xls", ".xlsm", ".json"
    }

    files = [
        p for p in DATA_DIR.iterdir()
        if p.is_file()
        and p.suffix.lower() in supported
        and p.stat().st_size > 0
    ]

    if not files:
        raise FileNotFoundError(
            f"No supported non-empty input files found in "
            f"{DATA_DIR}. Use --input to specify a file."
        )

    return max(
        files,
        key=lambda p: p.stat().st_mtime
    )


def generate_ai_analysis(analysis: dict[str, Any], kind: str) -> dict[str, Any]:

    api_key = os.getenv("GEMINI_API_KEY")

    if not api_key:
       print("GEMINI ERROR: API key not found")
       return {}

    print("GEMINI: API key found")

    url = (
        "https://generativelanguage.googleapis.com/v1beta/"
        "models/gemini-3.5-flash-lite:generateContent"
    )

    
    prompt = f"""
You are a professional business data analyst.

Analyse the following verified business analysis.

Dataset type: {kind}
Metrics: {json.dumps(analysis.get("metrics", []), default=str)}
Factual observations: {json.dumps(analysis.get("findings", []), default=str)}
Data quality issues: {json.dumps(analysis.get("quality", []), default=str)}

Generate useful business interpretation based ONLY on this evidence.

Return valid JSON with exactly these keys:
{{
    "executive_summary": "A concise summary",
    "business_insights": ["Insight 1"],
    "recommendations": ["Recommendation 1"],
    "risks": ["Risk 1"],
    "anomaly_explanations": ["Explanation 1"],
    "limitations": ["Limitation 1"]
}}

STRICT ANALYSIS RULES:

1. EVIDENCE AND ACCURACY
- Never invent numbers, facts, trends, causes, or business context.
- Use only metrics and observations supplied above.
- Do not present assumptions or possible explanations as verified facts.
- If evidence is insufficient, omit the claim.

2. BUSINESS INSIGHTS
- Explain meaningful patterns and their business significance.
- Include percentages or proportions when they are available in the evidence.
- Do not call a product, region, or category highly concentrated without supporting figures.
- Avoid repeating the same metric unnecessarily.

3. RECOMMENDATIONS
- Make recommendations specific and practical.
- Recommendations may suggest investigating possible causes.
- Use wording such as "Investigate whether..." or "Assess whether..."
- Never say or imply that an unverified cause actually caused an outcome.
- Clearly distinguish hypotheses from verified findings.
- Do not recommend actions unsupported by the dataset.

4. BUSINESS RISKS
- Identify only risks reasonably supported by the available evidence.
- Explain the evidence behind each risk.
- Do not exaggerate the severity or likelihood of a risk.
- Return an empty list when no meaningful risk can be established.

5. ANOMALY EXPLANATIONS
- Explain genuine unusual values or patterns only when they are identified in the supplied evidence.
- Do not classify ordinary calculations or derived metrics as anomalies.
- Do not invent reasons for unusual values.
- Return an empty list if no genuine anomalies are identified.

6. LIMITATIONS
- State important restrictions in the dataset or analysis.
- Distinguish historical observations from forecasts.
- Mention ambiguous fields, small sample sizes, or missing information only when supported by the evidence.
- Do not generate generic limitations.

7. GENERAL
- Never invent currency symbols, units, or date ranges.
- Keep the language professional, clear, and concise.
- Do not force content into any section.
- Return empty lists for sections without sufficient evidence.
- Return JSON only, with no Markdown fences or additional commentary.
"""


    try:
        response = requests.post(
            url,
            params={"key": api_key},
            json={
                "contents": [
                    {
                        "parts": [
                            {"text": prompt}
                        ]
                    }
                ],
                "generationConfig": {
                    "responseMimeType": "application/json",
                    "temperature": 0.2
                }
            },
            timeout=60
        )

        response.raise_for_status()

        result = response.json()

        text = result["candidates"][0]["content"]["parts"][0]["text"]

        ai_data = json.loads(text)

        expected_keys = [
            "executive_summary",
            "business_insights",
            "recommendations",
            "risks",
            "anomaly_explanations",
            "limitations"
        ]

        for key in expected_keys:
            if key not in ai_data:
                return {}

        if not isinstance(ai_data["executive_summary"], str):
            return {}

        for key in expected_keys[1:]:
            if not isinstance(ai_data[key], list):
                return {}

            if not all(
                isinstance(item, str)
                for item in ai_data[key]
            ):
                return {}

        return ai_data

    except Exception as e:
        print("GEMINI ERROR:", repr(e))
        return {}



def process_file(
    input_path: Path,
    output_dir: Path,
    sheet: str | None = None
) -> dict[str, Any]:

    import shutil
    import tempfile
    from copy import copy
    from pypdf import PdfWriter
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    input_path = Path(input_path).expanduser().resolve()
    output_dir = Path(output_dir).expanduser().resolve()

    if not input_path.exists():
        raise FileNotFoundError(
            f"Input file not found: {input_path}"
        )

    output_dir.mkdir(parents=True, exist_ok=True)

    ext = input_path.suffix.lower()

    # MULTI-SHEET EXCEL PROCESSING
    if ext in {".xlsx", ".xlsm", ".xls"} and sheet is None:

        sheets = read_input(
            input_path,
            all_sheets=True
        )

        if not sheets:
            raise ValueError(
                "No non-empty worksheets were found."
            )

        if len(sheets) == 1:
            sheet_name = next(iter(sheets))

            return process_file(
                input_path,
                output_dir,
                sheet=sheet_name
            )

        excel_path = (
            output_dir /
            f"{input_path.stem}_business_report.xlsx"
        )

        pdf_path = (
            output_dir /
            f"{input_path.stem}_business_report.pdf"
        )

        quality_path = (
            output_dir /
            f"{input_path.stem}_data_quality.csv"
        )

        chart_output_dir = output_dir / "combined_charts"
        chart_output_dir.mkdir(exist_ok=True)

        results = []
        quality_frames = []
        all_chart_paths = []
        pdf_files = []

        with tempfile.TemporaryDirectory(
            dir=output_dir
        ) as temp_name:

            temp_root = Path(temp_name)

            for index, sheet_name in enumerate(
                sheets.keys(),
                start=1
            ):

                print(
                    f"\nProcessing sheet {index}: {sheet_name}"
                )

                sheet_dir = temp_root / f"sheet_{index}"
                sheet_dir.mkdir(parents=True)

                result = process_file(
                    input_path=input_path,
                    output_dir=sheet_dir,
                    sheet=sheet_name
                )

                results.append(
                    (sheet_name, result)
                )

                pdf_files.append(
                    Path(result["pdf_path"])
                )

                quality = pd.read_csv(
                    result["quality_path"]
                )

                quality.insert(
                    0,
                    "Source Sheet",
                    sheet_name
                )

                quality_frames.append(quality)

                for chart_index, chart_path in enumerate(
                    result["chart_paths"],
                    start=1
                ):

                    source_chart = Path(chart_path)

                    destination = (
                        chart_output_dir /
                        f"sheet_{index}_chart_{chart_index}"
                        f"{source_chart.suffix}"
                    )

                    shutil.copy2(
                        source_chart,
                        destination
                    )

                    all_chart_paths.append(destination)

            # CREATE COMBINED EXCEL WORKBOOK
            combined_wb = Workbook()

            overview = combined_wb.active
            overview.title = "Workbook Overview"

            overview.append([
                "Source Sheet",
                "Dataset Type",
                "Records Analysed",
                "Columns",
                "Charts"
            ])

            for sheet_name, result in results:
                overview.append([
                    sheet_name,
                    result["dataset_type"],
                    result["rows"],
                    result["columns"],
                    result["chart_count"]
                ])

            header_fill = PatternFill(
                "solid",
                fgColor="17365D"
            )

            header_font = Font(
                color="FFFFFF",
                bold=True
            )

            for cell in overview[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center"
                )

            overview.freeze_panes = "A2"
            overview.sheet_view.showGridLines = False
            overview.auto_filter.ref = overview.dimensions

            for column in overview.columns:
                max_length = max(
                    len(str(cell.value or ""))
                    for cell in column
                )

                overview.column_dimensions[
                    column[0].column_letter
                ].width = min(max(max_length + 3, 15), 40)

            # COPY EACH INDIVIDUAL REPORT INTO THE COMBINED WORKBOOK
            used_names = {"Workbook Overview"}

            for index, (sheet_name, result) in enumerate(
                results,
                start=1
            ):

                source_wb = load_workbook(
                    Path(result["excel_path"])
                )

                safe_prefix = "".join(
                    c for c in sheet_name
                    if c not in '[]:*?/\\'
                ).strip() or f"Sheet{index}"

                for source_ws in source_wb.worksheets:

                    base_name = (
                        f"{safe_prefix[:12]}_"
                        f"{source_ws.title}"
                    )[:31]

                    new_name = base_name
                    counter = 1

                    while new_name in used_names:
                        suffix = f"_{counter}"
                        new_name = (
                            base_name[:31-len(suffix)] + suffix
                        )
                        counter += 1

                    used_names.add(new_name)

                    target_ws = combined_wb.create_sheet(
                        title=new_name
                    )

                    for row in source_ws.iter_rows():
                        for source_cell in row:

                            target_cell = target_ws.cell(
                                row=source_cell.row,
                                column=source_cell.column,
                                value=source_cell.value
                            )

                            if source_cell.has_style:
                                target_cell._style = copy(
                                    source_cell._style
                                )

                            if source_cell.number_format:
                                target_cell.number_format = (
                                    source_cell.number_format
                                )

                            if source_cell.alignment:
                                target_cell.alignment = copy(
                                    source_cell.alignment
                                )

                            if source_cell.protection:
                                target_cell.protection = copy(
                                    source_cell.protection
                                )

                            if source_cell.hyperlink:
                                target_cell._hyperlink = copy(
                                    source_cell.hyperlink
                                )

                    for merged_range in source_ws.merged_cells.ranges:
                        target_ws.merge_cells(
                            str(merged_range)
                        )

                    for key, dimension in (
                        source_ws.column_dimensions.items()
                    ):
                        target_ws.column_dimensions[key] = copy(
                            dimension
                        )

                    for key, dimension in (
                        source_ws.row_dimensions.items()
                    ):
                        target_ws.row_dimensions[key] = copy(
                            dimension
                        )

                    target_ws.freeze_panes = (
                        source_ws.freeze_panes
                    )

                    target_ws.sheet_view.showGridLines = False

                    target_ws.sheet_format = copy(
                        source_ws.sheet_format
                    )

                    target_ws.sheet_properties = copy(
                        source_ws.sheet_properties
                    )

                    target_ws.page_margins = copy(
                        source_ws.page_margins
                    )

                    target_ws.page_setup = copy(
                        source_ws.page_setup
                    )

                    if source_ws.auto_filter.ref:
                        target_ws.auto_filter.ref = (
                            source_ws.auto_filter.ref
                        )

                    for image in source_ws._images:
                        copied_image = copy(image)
                        target_ws.add_image(
                            copied_image,
                            copy(image.anchor)
                        )

                source_wb.close()

            combined_wb.save(excel_path)
            combined_wb.close()

            # COMBINE ALL QUALITY LOGS
            combined_quality = pd.concat(
                quality_frames,
                ignore_index=True
            )

            combined_quality.to_csv(
                quality_path,
                index=False,
                encoding="utf-8-sig"
            )

            # COMBINE ALL PDF REPORTS
            writer = PdfWriter()

            try:
                for pdf_file in pdf_files:
                    writer.append(str(pdf_file))

                with open(pdf_path, "wb") as output_file:
                    writer.write(output_file)

            finally:
                writer.close()

        total_rows = sum(
            result["rows"]
            for _, result in results
        )

        total_columns = sum(
            result["columns"]
            for _, result in results
        )

        total_charts = sum(
            result["chart_count"]
            for _, result in results
        )

        combined_findings = []

        combined_metrics = []

        recognised_fields = {}

        for sheet_name, result in results:

            recognised_fields[sheet_name] = (
                result["recognised_fields"]
            )

            combined_findings.append(
                f"--- {sheet_name} ---"
            )

            combined_findings.extend(
                result["findings"]
            )

            for metric_name, metric_value in result["metrics"]:
                combined_metrics.append(
                    (f"{sheet_name} - {metric_name}", metric_value)
                )

        return {
            "input_file": input_path.name,
            "source_detail": "Multiple Excel worksheets",
            "dataset_type": "Multiple Datasets",
            "rows": total_rows,
            "columns": total_columns,
            "recognised_fields": recognised_fields,
            "metrics": combined_metrics,
            "findings": combined_findings,
            "excel_path": str(excel_path),
            "pdf_path": str(pdf_path),
            "quality_path": str(quality_path),
            "chart_paths": [
                str(p) for p in all_chart_paths
            ],
            "chart_count": total_charts
        }

    # EXISTING SINGLE-SHEET / NON-EXCEL PROCESSING
    df, source_detail = read_input(
        input_path,
        sheet
    )

    columns, recognition_notes = recognize_columns(df)

    cleaned, cleaning_notes = clean_data(
        df,
        columns
    )

    kind = classify_dataset(columns)

    analysis = analyze(
        cleaned,
        columns,
        kind
    )

    all_notes = recognition_notes + cleaning_notes

    if all_notes:
        analysis["findings"] = (
            all_notes[:5] + analysis["findings"]
        )

    ai_analysis = generate_ai_analysis(
        analysis,
        kind
    )

    if ai_analysis:
        analysis.update(ai_analysis)

    print("GEMINI AI OUTPUT:", ai_analysis)

    chart_paths = save_charts(
        analysis["charts"],
        output_dir
    )

    excel_path = (
        output_dir /
        f"{input_path.stem}_business_report.xlsx"
    )

    pdf_path = (
        output_dir /
        f"{input_path.stem}_business_report.pdf"
    )

    quality_path = (
        output_dir /
        f"{input_path.stem}_data_quality.csv"
    )

    summary_df = pd.DataFrame(
        analysis["metrics"],
        columns=["Metric", "Value"]
    )

    findings_df = pd.DataFrame(
        analysis["findings"],
        columns=["Business Observations"]
    )

    quality_df = pd.DataFrame(
        analysis["quality"],
        columns=["Check", "Column", "Count", "Detail"]
    )

    if not quality_df.empty:
        quality_df = quality_df[
            ["Check", "Column", "Count", "Detail"]
        ]

    with pd.ExcelWriter(
        excel_path,
        engine="openpyxl"
    ) as writer:

        summary_df.to_excel(
            writer,
            sheet_name="Business Summary",
            index=False
        )

        cleaned.to_excel(
            writer,
            sheet_name="Processed Data",
            index=False
        )

        findings_df.to_excel(
            writer,
            sheet_name="Business Observations",
            index=False
        )

        quality_df.to_excel(
            writer,
            sheet_name="Data Quality",
            index=False
        )

        if analysis["inventory_status"]:
            inventory_df = pd.DataFrame(
                analysis["inventory_status"]
            )

            inventory_df.to_excel(
                writer,
                sheet_name="Inventory Reorder Status",
                index=False
            )

        for i, (title, series, label) in enumerate(
            analysis["charts"],
            start=1
        ):

            safe_sheet = f"Analysis {i}"[:31]

            series.rename(label).to_frame().to_excel(
                writer,
                sheet_name=safe_sheet
            )

    format_excel(
        excel_path,
        chart_paths,
        analysis
    )

    generate_pdf(
        input_path.name,
        kind,
        analysis,
        chart_paths,
        pdf_path
    )

    quality_df.to_csv(
        quality_path,
        index=False,
        encoding="utf-8-sig"
    )

    return {
        "input_file": input_path.name,
        "source_detail": source_detail,
        "dataset_type": kind,
        "rows": len(cleaned),
        "columns": len(cleaned.columns),
        "recognised_fields": columns,
        "metrics": analysis["metrics"],
        "findings": analysis["findings"],
        "excel_path": str(excel_path),
        "pdf_path": str(pdf_path),
        "quality_path": str(quality_path),
        "chart_paths": [str(p) for p in chart_paths],
        "chart_count": len(chart_paths)
    }


def main() -> int:

    parser = argparse.ArgumentParser(
        description=(
            "Automated business reporting from "
            "CSV, Excel and JSON files."
        )
    )

    parser.add_argument(
        "--input",
        type=Path,
        help=(
            "Input file path. If omitted, the newest "
            "supported file in data/ is used."
        )
    )

    parser.add_argument(
        "--sheet",
        type=str,
        help="Excel sheet name. Defaults to the first sheet."
    )

    parser.add_argument(
        "--output-dir",
        type=Path,
        default=REPORTS_DIR,
        help="Folder for generated reports."
    )

    args = parser.parse_args()

    try:
        input_path = choose_input(args.input)

        print(f"\nReading: {input_path.name}")

        result = process_file(
            input_path=input_path,
            output_dir=args.output_dir,
            sheet=args.sheet
        )

        print(
            f"Rows: {result['rows']:,} | "
            f"Columns: {result['columns']}"
        )

        print(f"Dataset type: {result['dataset_type']}")

        print(
            f"Recognised fields: "
            f"{result['recognised_fields'] if result['recognised_fields'] else 'No standard fields recognised'}"
        )

        print("\nREPORTS GENERATED")
        print(f"Excel: {result['excel_path']}")
        print(f"PDF:   {result['pdf_path']}")
        print(f"Quality log: {result['quality_path']}")
        print(f"Charts: {result['chart_count']}")

        print(
            "\nNote: review the recognised fields and "
            "Data Quality sheet before sharing a report with a client."
        )

        return 0

    except Exception as exc:
        print(
            f"\nERROR: {exc}",
            file=sys.stderr
        )
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
