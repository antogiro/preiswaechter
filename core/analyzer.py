"""Price & stock diff engine, data-science anomaly detector, EAN validator, and margin simulator."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from typing import Optional

import pandas as pd

from core.parser import normalize_id, parse_price, parse_stock


@dataclass
class ColumnMapping:
    sku_col: str
    price_col: str
    name_col: Optional[str] = None
    ean_col: Optional[str] = None
    stock_col: Optional[str] = None


@dataclass
class MarginConfig:
    target_margin_pct: float = 35.0      # Desired net profit margin on net selling price
    marketplace_fee_pct: float = 15.0    # e.g. Amazon / eBay / Payment fees
    vat_pct: float = 19.0                # German MwSt.
    shipping_cost_net: float = 4.50      # Average outbound shipping / handling cost (net)
    rounding_mode: str = ".90"           # ".90", ".99", ".95", "none"
    prices_are_gross: bool = False       # Whether supplier list prices include VAT
    ek_discount1_pct: float = 0.0        # Cascading supplier discount 1 (%)
    ek_discount2_pct: float = 0.0        # Cascading supplier discount 2 (%)


@dataclass
class AnalysisResult:
    merged: pd.DataFrame
    increased: pd.DataFrame
    decreased: pd.DataFrame
    unchanged: pd.DataFrame
    new_items: pd.DataFrame
    removed_items: pd.DataFrame
    anomalies: pd.DataFrame
    ean_issues: pd.DataFrame
    stockouts: pd.DataFrame
    summary: dict


def validate_ean13(ean: str) -> tuple[bool, str]:
    """Validate an EAN-13/EAN-8 code and detect classic Excel corruption patterns."""
    if not ean:
        return True, ""
    s = ean.strip()
    if re.search(r"[eE]\+?\d+", s):
        return False, "Excel-Schaden (wissenschaftliche Notation, z. B. 4.26E+12)"
    if not s.isdigit():
        return False, "Enthält ungültige Zeichen"
    if len(s) == 12:
        # Very common Excel bug: leading zero stripped from 13-digit EAN!
        if _ean13_checksum_valid("0" + s):
            return False, "Führende Null fehlt (Excel hat '0' abgeschnitten → reparierbar)"
        return False, "Nur 12 Stellen (ungültige EAN-13)"
    if len(s) == 13:
        if _ean13_checksum_valid(s):
            return True, ""
        return False, "Falsche EAN-13-Prüfziffer"
    if len(s) == 8:
        if _ean8_checksum_valid(s):
            return True, ""
        return False, "Falsche EAN-8-Prüfziffer"
    return False, f"Ungewöhnliche Länge ({len(s)} Stellen)"


def _ean13_checksum_valid(code: str) -> bool:
    if len(code) != 13 or not code.isdigit():
        return False
    digits = [int(d) for d in code]
    total = sum(d * (1 if i % 2 == 0 else 3) for i, d in enumerate(digits[:12]))
    check = (10 - (total % 10)) % 10
    return check == digits[12]


def _ean8_checksum_valid(code: str) -> bool:
    if len(code) != 8 or not code.isdigit():
        return False
    digits = [int(d) for d in code]
    total = sum(d * (3 if i % 2 == 0 else 1) for i, d in enumerate(digits[:7]))
    check = (10 - (total % 10)) % 10
    return check == digits[7]


def psychological_round(price_gross: float, mode: str) -> float:
    """Round gross selling price to retail-friendly endings (.90, .95, .99)."""
    if price_gross <= 0 or mode == "none":
        return round(price_gross, 2)
    ending = {".90": 0.90, ".95": 0.95, ".99": 0.99}.get(mode, 0.90)
    floor_val = math.floor(price_gross)
    candidate = floor_val + ending
    if candidate < price_gross - 0.15:
        candidate = floor_val + 1 + ending
    return round(candidate, 2)


def apply_ek_discounts(price: Optional[float], cfg: MarginConfig) -> Optional[float]:
    """Apply cascading supplier discounts (EK Liste - Rabatt 1 - Rabatt 2 = EK Netto)."""
    if price is None or pd.isna(price):
        return None
    val = float(price)
    if cfg.prices_are_gross:
        val = val / (1.0 + cfg.vat_pct / 100.0)
    if cfg.ek_discount1_pct > 0:
        val = val * (1.0 - cfg.ek_discount1_pct / 100.0)
    if cfg.ek_discount2_pct > 0:
        val = val * (1.0 - cfg.ek_discount2_pct / 100.0)
    return round(val, 4)


def calculate_recommended_vk(ek_net: Optional[float], cfg: MarginConfig) -> Optional[float]:
    """
    Calculate recommended gross selling price (VK Brutto) from effective EK Netto
    so that after VAT, marketplace fees (charged on gross), and net shipping,
    the target net margin holds.
    """
    if ek_net is None or pd.isna(ek_net) or ek_net <= 0:
        return None

    # Margin & fee denominator:
    # Net revenue = VK_net = VK_gross / (1 + vat)
    # Marketplace fee = fee_pct * VK_gross = fee_pct * (1 + vat) * VK_net
    # Profit = VK_net - ek_net - shipping_net - fee_pct * (1 + vat) * VK_net
    # Require Profit / VK_net = target_margin_pct
    vat_factor = 1.0 + cfg.vat_pct / 100.0
    effective_fee_on_net = (cfg.marketplace_fee_pct / 100.0) * vat_factor
    denom = 1.0 - (cfg.target_margin_pct / 100.0) - effective_fee_on_net
    if denom <= 0.05:
        return None
    vk_net = (ek_net + cfg.shipping_cost_net) / denom
    vk_gross = vk_net * vat_factor
    return psychological_round(vk_gross, cfg.rounding_mode)


def _prepare_frame(df: pd.DataFrame, mapping: ColumnMapping, suffix: str) -> pd.DataFrame:
    out = pd.DataFrame()
    out["sku"] = df[mapping.sku_col].map(normalize_id)
    out[f"price_{suffix}"] = df[mapping.price_col].map(parse_price)
    if mapping.name_col and mapping.name_col in df.columns:
        out[f"name_{suffix}"] = df[mapping.name_col].astype(str).str.strip()
    else:
        out[f"name_{suffix}"] = ""
    if mapping.ean_col and mapping.ean_col in df.columns:
        out[f"ean_{suffix}"] = df[mapping.ean_col].map(normalize_id)
    else:
        out[f"ean_{suffix}"] = ""
    if mapping.stock_col and mapping.stock_col in df.columns:
        out[f"stock_{suffix}"] = df[mapping.stock_col].map(parse_stock)
    else:
        out[f"stock_{suffix}"] = None

    # Drop blank SKUs and deduplicate keeping the last entry
    out = out[out["sku"] != ""].drop_duplicates(subset=["sku"], keep="last").reset_index(drop=True)
    return out


def run_analysis(
    old_df: pd.DataFrame,
    new_df: pd.DataFrame,
    old_map: ColumnMapping,
    new_map: ColumnMapping,
    margin_cfg: MarginConfig,
    anomaly_up_pct: float = 200.0,
    anomaly_down_pct: float = -65.0,
) -> AnalysisResult:
    """Compare old and new supplier lists, detect anomalies & EAN bugs, and simulate margins."""
    old_clean = _prepare_frame(old_df, old_map, "old")
    new_clean = _prepare_frame(new_df, new_map, "new")

    merged = pd.merge(old_clean, new_clean, on="sku", how="outer", indicator=True)

    merged["name"] = merged["name_new"].fillna("").where(
        merged["name_new"].fillna("") != "", merged["name_old"].fillna("")
    )
    merged["ean"] = merged["ean_new"].fillna("").where(
        merged["ean_new"].fillna("") != "", merged["ean_old"].fillna("")
    )

    # Keep raw list prices and compute effective net EK after cascading Rabatt 1 & Rabatt 2
    merged["list_price_old"] = merged["price_old"]
    merged["list_price_new"] = merged["price_new"]
    merged["price_old"] = merged["list_price_old"].map(lambda p: apply_ek_discounts(p, margin_cfg))
    merged["price_new"] = merged["list_price_new"].map(lambda p: apply_ek_discounts(p, margin_cfg))

    # Price diff calculations (based on effective EK Netto)
    merged["diff_eur"] = merged["price_new"] - merged["price_old"]
    merged["diff_pct"] = (
        (merged["price_new"] - merged["price_old"]) / merged["price_old"] * 100.0
    ).where((merged["price_old"].notna()) & (merged["price_old"] > 0) & (merged["price_new"].notna()))

    # Status classification
    def classify(row: pd.Series) -> str:
        if row["_merge"] == "right_only":
            return "Neu"
        if row["_merge"] == "left_only":
            return "Entfallen"
        if pd.isna(row["price_old"]) or pd.isna(row["price_new"]):
            return "Preis fehlt"
        if row["diff_eur"] > 0.005:
            return "Gestiegen"
        if row["diff_eur"] < -0.005:
            return "Gesunken"
        return "Unverändert"

    merged["status"] = merged.apply(classify, axis=1)

    # Anomaly / supplier typo detection (e.g. decimal shift 12,50 -> 1250,00 or 12,50 -> 1,25)
    def detect_anomaly(row: pd.Series) -> str:
        if row["_merge"] != "both":
            return ""
        p_old = row["price_old"]
        p_new = row["price_new"]
        if pd.isna(p_old) or pd.isna(p_new):
            return "Fehlender Preiswert"
        if p_new == 0 and p_old > 0:
            return "Preis plötzlich 0,00 € (möglicher Exportfehler)"
        if p_old > 0:
            ratio = p_new / p_old
            if 9.5 <= ratio <= 10.5 or 95 <= ratio <= 105:
                return f"Kommafehler vermutet ({p_old:.2f} → {p_new:.2f} €, Faktor ~{ratio:.0f}x)"
            if 0.095 <= ratio <= 0.105 or 0.0095 <= ratio <= 0.0105:
                return f"Kommafehler vermutet ({p_old:.2f} → {p_new:.2f} €, Faktor ~{ratio:.2f}x)"
            pct = row["diff_pct"]
            if pd.notna(pct) and pct >= anomaly_up_pct:
                return f"Extremer Preissprung (+{pct:.1f} %)"
            if pd.notna(pct) and pct <= anomaly_down_pct:
                return f"Extremer Preissturz ({pct:.1f} %)"
        return ""

    merged["anomaly_reason"] = merged.apply(detect_anomaly, axis=1)
    merged["is_anomaly"] = merged["anomaly_reason"] != ""

    # EAN validation + auto-fix suggestion
    ean_checks = merged["ean"].map(validate_ean13)
    merged["ean_valid"] = ean_checks.map(lambda x: x[0])
    merged["ean_issue"] = ean_checks.map(lambda x: x[1])
    merged["ean_fixed"] = merged.apply(
        lambda r: ("0" + r["ean"]) if "Führende Null fehlt" in r["ean_issue"] else r["ean"],
        axis=1,
    )

    # Margin & Recommended VK simulation
    merged["vk_old_rec"] = merged["price_old"].map(lambda p: calculate_recommended_vk(p, margin_cfg))
    merged["vk_new_rec"] = merged["price_new"].map(lambda p: calculate_recommended_vk(p, margin_cfg))
    merged["vk_diff_rec"] = merged["vk_new_rec"] - merged["vk_old_rec"]

    # Stockout detection
    merged["stockout_warning"] = (
        (merged["stock_old"].notna())
        & (merged["stock_old"] > 0)
        & (merged["stock_new"].notna())
        & (merged["stock_new"] <= 0)
    )

    increased = merged[merged["status"] == "Gestiegen"].sort_values("diff_pct", ascending=False)
    decreased = merged[merged["status"] == "Gesunken"].sort_values("diff_pct", ascending=True)
    unchanged = merged[merged["status"] == "Unverändert"]
    new_items = merged[merged["status"] == "Neu"]
    removed_items = merged[merged["status"] == "Entfallen"]
    anomalies = merged[merged["is_anomaly"]].sort_values("diff_pct", ascending=False)
    ean_issues = merged[~merged["ean_valid"]]
    stockouts = merged[merged["stockout_warning"]]

    # Non-anomalous average increase for realistic inflation KPI
    clean_inc = increased[~increased["is_anomaly"]]
    avg_inc_pct = float(clean_inc["diff_pct"].mean()) if len(clean_inc) > 0 else 0.0
    max_inc_pct = float(clean_inc["diff_pct"].max()) if len(clean_inc) > 0 else 0.0

    summary = {
        "total_old": len(old_clean),
        "total_new": len(new_clean),
        "increased_count": len(increased),
        "decreased_count": len(decreased),
        "unchanged_count": len(unchanged),
        "new_count": len(new_items),
        "removed_count": len(removed_items),
        "anomaly_count": len(anomalies),
        "ean_issue_count": len(ean_issues),
        "stockout_count": len(stockouts),
        "avg_increase_pct": round(avg_inc_pct, 2),
        "max_increase_pct": round(max_inc_pct, 2),
    }

    return AnalysisResult(
        merged=merged,
        increased=increased,
        decreased=decreased,
        unchanged=unchanged,
        new_items=new_items,
        removed_items=removed_items,
        anomalies=anomalies,
        ean_issues=ean_issues,
        stockouts=stockouts,
        summary=summary,
    )


@dataclass
class SupplierInput:
    supplier_name: str
    df: pd.DataFrame
    ean_col: str
    price_col: str
    sku_col: Optional[str] = None
    name_col: Optional[str] = None
    stock_col: Optional[str] = None


@dataclass
class MultiSupplierResult:
    comparison: pd.DataFrame
    matched_only: pd.DataFrame
    supplier_names: list[str]
    summary: dict


def compare_suppliers_by_ean(
    suppliers: list[SupplierInput],
    est_units_per_month: int = 20,
) -> MultiSupplierResult:
    """
    Match products across 2+ supplier lists via (auto-repaired) EAN-13/EAN-8
    and highlight the cheapest supplier and potential savings per item.
    """
    frames: list[pd.DataFrame] = []
    names: list[str] = []

    for idx, sup in enumerate(suppliers):
        sup_label = sup.supplier_name.strip() or f"Lieferant {idx + 1}"
        # Ensure unique supplier labels
        if sup_label in names:
            sup_label = f"{sup_label} ({idx + 1})"
        names.append(sup_label)

        raw_ean = sup.df[sup.ean_col].map(normalize_id)
        fixed_ean = raw_ean.map(
            lambda e: ("0" + e) if (len(e) == 12 and e.isdigit() and _ean13_checksum_valid("0" + e)) else e
        )
        part = pd.DataFrame(
            {
                "ean": fixed_ean,
                "price": sup.df[sup.price_col].map(parse_price),
                "sku": sup.df[sup.sku_col].map(normalize_id) if sup.sku_col and sup.sku_col in sup.df.columns else "",
                "name": sup.df[sup.name_col].astype(str).str.strip() if sup.name_col and sup.name_col in sup.df.columns else "",
                "stock": sup.df[sup.stock_col].map(parse_stock) if sup.stock_col and sup.stock_col in sup.df.columns else None,
            }
        )
        part = part[(part["ean"] != "") & (part["price"].notna()) & (part["price"] > 0)]
        # Keep cheapest price if a supplier lists duplicate EANs
        part = part.sort_values("price").drop_duplicates(subset=["ean"], keep="first")
        part = part.rename(
            columns={
                "price": f"EK {sup_label} (€)",
                "sku": f"SKU {sup_label}",
                "name": f"Name {sup_label}",
                "stock": f"Bestand {sup_label}",
            }
        )
        frames.append(part)

    if not frames:
        empty = pd.DataFrame()
        return MultiSupplierResult(empty, empty, [], {"total_eans": 0, "matched_eans": 0})

    merged = frames[0]
    for f in frames[1:]:
        merged = pd.merge(merged, f, on="ean", how="outer")

    # Pick first non-empty product name across suppliers
    name_cols = [f"Name {n}" for n in names if f"Name {n}" in merged.columns]
    merged["Artikelname"] = ""
    for nc in name_cols:
        merged["Artikelname"] = merged["Artikelname"].where(merged["Artikelname"] != "", merged[nc].fillna(""))

    price_cols = [f"EK {n} (€)" for n in names]

    def _row_stats(row: pd.Series) -> pd.Series:
        valid = {n: float(row[f"EK {n} (€)"]) for n in names if pd.notna(row[f"EK {n} (€)"]) and float(row[f"EK {n} (€)"]) > 0}
        if not valid:
            return pd.Series([0, "", None, "", None, 0.0, 0.0])
        best_sup = min(valid, key=valid.get)
        worst_sup = max(valid, key=valid.get)
        best_p = valid[best_sup]
        worst_p = valid[worst_sup]
        save_eur = round(worst_p - best_p, 2)
        save_pct = round((save_eur / worst_p * 100.0), 2) if worst_p > 0 else 0.0
        return pd.Series([len(valid), best_sup, best_p, worst_sup, worst_p, save_eur, save_pct])

    stats = merged.apply(_row_stats, axis=1)
    stats.columns = [
        "Anbieter_Anzahl",
        "Günstigster Lieferant",
        "Bestpreis (€)",
        "Teuerster Lieferant",
        "Höchstpreis (€)",
        "Ersparnis (€)",
        "Ersparnis (%)",
    ]
    merged = pd.concat([merged, stats], axis=1)

    ordered_cols = (
        ["ean", "Artikelname", "Anbieter_Anzahl", "Günstigster Lieferant", "Bestpreis (€)", "Ersparnis (€)", "Ersparnis (%)"]
        + price_cols
    )
    comparison = merged[ordered_cols].rename(columns={"ean": "EAN"}).sort_values(
        ["Anbieter_Anzahl", "Ersparnis (%)"], ascending=[False, False]
    ).reset_index(drop=True)

    matched_only = comparison[comparison["Anbieter_Anzahl"] >= 2].copy().reset_index(drop=True)
    cheaper_found = matched_only[matched_only["Ersparnis (€)"] > 0.005]
    winner_counts = (
        matched_only["Günstigster Lieferant"].value_counts().to_dict() if len(matched_only) > 0 else {}
    )
    monthly_savings = round(float(cheaper_found["Ersparnis (€)"].sum()) * est_units_per_month, 2) if len(cheaper_found) > 0 else 0.0
    avg_save_pct = round(float(cheaper_found["Ersparnis (%)"].mean()), 2) if len(cheaper_found) > 0 else 0.0

    summary = {
        "total_eans": len(comparison),
        "matched_eans": len(matched_only),
        "savings_items": len(cheaper_found),
        "avg_savings_pct": avg_save_pct,
        "monthly_savings_eur": monthly_savings,
        "annual_savings_eur": round(monthly_savings * 12, 2),
        "winner_counts": winner_counts,
    }
    return MultiSupplierResult(
        comparison=comparison,
        matched_only=matched_only,
        supplier_names=names,
        summary=summary,
    )
