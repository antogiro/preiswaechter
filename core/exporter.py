"""Exporters for JTL-Ameise CSVs (EK & VK), multi-sheet Excel reports, and supplier negotiation emails."""

from __future__ import annotations

import io
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core.analyzer import AnalysisResult


def _fmt_de_number(val: object) -> str:
    if val is None or pd.isna(val):
        return ""
    return f"{float(val):.2f}".replace(".", ",")


def _fmt_en_number(val: object) -> str:
    if val is None or pd.isna(val):
        return ""
    return f"{float(val):.2f}"


def build_platform_export_csv(
    result: AnalysisResult,
    platform: str,
    supplier_name: str = "",
    exclude_anomalies: bool = True,
    use_fixed_ean: bool = True,
    only_changed_or_new: bool = False,
) -> tuple[bytes, str]:
    """
    Generate ready-to-import CSVs for JTL-Ameise, Shopify, Shopware 6, or Billbee.
    Returns (csv_bytes, suggested_filename).
    """
    slug = (supplier_name or "lieferant").lower().replace(" ", "_")

    if platform == "JTL-Ameise":
        return (
            build_jtl_ek_csv(
                result,
                supplier_name=supplier_name,
                exclude_anomalies=exclude_anomalies,
                use_fixed_ean=use_fixed_ean,
                only_changed_or_new=only_changed_or_new,
            ),
            f"jtl_ameise_ek_{slug}.csv",
        )

    df = result.merged[result.merged["_merge"] != "left_only"].copy()
    if exclude_anomalies:
        df = df[~df["is_anomaly"]]
    if only_changed_or_new:
        df = df[df["status"].isin(["Gestiegen", "Gesunken", "Neu"])]

    ean_col = "ean_fixed" if use_fixed_ean else "ean"

    if platform == "Shopify":
        out = pd.DataFrame(
            {
                "Variant SKU": df["sku"],
                "Variant Barcode": df[ean_col],
                "Title": df["name"],
                "Cost per item": df["price_new"].map(_fmt_en_number),
                "Variant Price": df["vk_new_rec"].map(_fmt_en_number),
                "Variant Inventory Qty": df["stock_new"].map(
                    lambda x: "" if pd.isna(x) else str(int(round(float(x))))
                ),
            }
        )
        return out.to_csv(sep=",", index=False, lineterminator="\r\n").encode("utf-8-sig"), f"shopify_import_{slug}.csv"

    if platform == "Shopware 6":
        out = pd.DataFrame(
            {
                "product_number": df["sku"],
                "ean": df[ean_col],
                "name": df["name"],
                "purchase_prices_net": df["price_new"].map(_fmt_en_number),
                "price_gross": df["vk_new_rec"].map(_fmt_en_number),
                "stock": df["stock_new"].map(
                    lambda x: "" if pd.isna(x) else str(int(round(float(x))))
                ),
            }
        )
        return out.to_csv(sep=";", index=False, lineterminator="\r\n").encode("utf-8-sig"), f"shopware6_import_{slug}.csv"

    # Billbee
    out = pd.DataFrame(
        {
            "SKU": df["sku"],
            "EAN": df[ean_col],
            "Titel": df["name"],
            "Einkaufspreis": df["price_new"].map(_fmt_de_number),
            "Preis": df["vk_new_rec"].map(_fmt_de_number),
            "Bestand": df["stock_new"].map(
                lambda x: "" if pd.isna(x) else str(int(round(float(x))))
            ),
        }
    )
    return out.to_csv(sep=";", index=False, lineterminator="\r\n").encode("utf-8-sig"), f"billbee_import_{slug}.csv"


def build_best_price_excel(matched_df: pd.DataFrame) -> bytes:
    """Export Multi-Supplier Best-Price comparison as a formatted Excel workbook."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Bestpreis-Vergleich"

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    green_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")

    headers = list(matched_df.columns)
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font

    for r_idx, (_, rec) in enumerate(matched_df.iterrows(), start=2):
        has_savings = float(rec.get("Ersparnis (€)", 0) or 0) > 0.005
        for c_idx, h in enumerate(headers, start=1):
            val = rec.get(h, "")
            if pd.isna(val):
                val = ""
            elif isinstance(val, float):
                val = round(val, 2)
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            if has_savings and h in {"Günstigster Lieferant", "Bestpreis (€)", "Ersparnis (€)", "Ersparnis (%)"}:
                cell.fill = green_fill

    for c_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(c_idx)
        max_len = max(
            len(str(ws.cell(row=r, column=c_idx).value or ""))
            for r in range(1, min(len(matched_df) + 2, 200))
        )
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 40)
    ws.freeze_panes = "A2"

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def build_jtl_ek_csv(
    result: AnalysisResult,
    supplier_name: str = "",
    exclude_anomalies: bool = True,
    use_fixed_ean: bool = True,
    only_changed_or_new: bool = False,
) -> bytes:
    """
    Generate a clean, UTF-8-SIG, semicolon-separated CSV ready for JTL-Ameise
    (Lieferantenartikel / Einkaufspreise & Bestände).
    """
    df = result.merged[result.merged["_merge"] != "left_only"].copy()
    if exclude_anomalies:
        df = df[~df["is_anomaly"]]
    if only_changed_or_new:
        df = df[df["status"].isin(["Gestiegen", "Gesunken", "Neu"])]

    ean_col = "ean_fixed" if use_fixed_ean else "ean"
    out = pd.DataFrame(
        {
            "Artikelnummer": df["sku"],
            "EAN": df[ean_col],
            "Artikelname": df["name"],
            "Lieferant": supplier_name,
            "EK Netto": df["price_new"].map(_fmt_de_number),
            "Lieferantenbestand": df["stock_new"].map(
                lambda x: "" if pd.isna(x) else str(int(round(float(x))))
            ),
            "Preisänderung (%)": df["diff_pct"].map(
                lambda x: "" if pd.isna(x) else f"{float(x):.2f}".replace(".", ",")
            ),
            "Status": df["status"],
        }
    )
    csv_str = out.to_csv(sep=";", index=False, lineterminator="\r\n")
    return csv_str.encode("utf-8-sig")


def build_jtl_vk_csv(
    result: AnalysisResult,
    exclude_anomalies: bool = True,
    only_increased: bool = True,
    use_fixed_ean: bool = True,
) -> bytes:
    """
    Generate a JTL-Ameise Verkaufspreis-Update CSV with psychologically rounded
    recommended gross selling prices (Std. VK Brutto).
    """
    df = result.merged[result.merged["vk_new_rec"].notna()].copy()
    if exclude_anomalies:
        df = df[~df["is_anomaly"]]
    if only_increased:
        df = df[df["status"] == "Gestiegen"]

    ean_col = "ean_fixed" if use_fixed_ean else "ean"
    out = pd.DataFrame(
        {
            "Artikelnummer": df["sku"],
            "EAN": df[ean_col],
            "Artikelname": df["name"],
            "Alter EK": df["price_old"].map(_fmt_de_number),
            "Neuer EK": df["price_new"].map(_fmt_de_number),
            "Empfohlener VK Brutto": df["vk_new_rec"].map(_fmt_de_number),
            "VK-Anpassung (€)": df["vk_diff_rec"].map(_fmt_de_number),
        }
    )
    csv_str = out.to_csv(sep=";", index=False, lineterminator="\r\n")
    return csv_str.encode("utf-8-sig")


def build_excel_report(result: AnalysisResult, supplier_name: str = "Lieferant") -> bytes:
    """Build a polished multi-tab Excel management report."""
    wb = Workbook()

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    red_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    green_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    amber_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")

    # Sheet 1: Übersicht
    ws_sum = wb.active
    ws_sum.title = "Übersicht"
    ws_sum["A1"] = f"PreisWächter Report – {supplier_name}"
    ws_sum["A1"].font = Font(size=15, bold=True, color="0F172A")
    ws_sum["A2"] = f"Erstellt am {datetime.now().strftime('%d.%m.%Y %H:%M')}"
    ws_sum["A2"].font = Font(italic=True, color="64748B")

    s = result.summary
    kpi_rows = [
        ("Kennzahl", "Wert"),
        ("Artikel (Alte Liste)", s["total_old"]),
        ("Artikel (Neue Liste)", s["total_new"]),
        ("Preise gestiegen", s["increased_count"]),
        ("Durchschn. Preissteigerung (ohne Ausreißer)", f"{s['avg_increase_pct']:.2f} %"),
        ("Preise gesunken", s["decreased_count"]),
        ("Unverändert", s["unchanged_count"]),
        ("Neue Artikel", s["new_count"]),
        ("Entfallene Artikel", s["removed_count"]),
        ("Verdächtige Lieferanten-Fehler (Anomalien)", s["anomaly_count"]),
        ("EAN-Probleme erkannt", s["ean_issue_count"]),
        ("Neu ausverkauft (Bestand → 0)", s["stockout_count"]),
    ]
    for r_idx, (label, val) in enumerate(kpi_rows, start=4):
        c1 = ws_sum.cell(row=r_idx, column=1, value=label)
        c2 = ws_sum.cell(row=r_idx, column=2, value=val)
        if r_idx == 4:
            c1.fill = header_fill
            c2.fill = header_fill
            c1.font = header_font
            c2.font = header_font
        else:
            c1.font = Font(bold=True)
    ws_sum.column_dimensions["A"].width = 45
    ws_sum.column_dimensions["B"].width = 20

    def write_table_sheet(title: str, df: pd.DataFrame, cols: list[tuple[str, str]], highlight_fill=None):
        ws = wb.create_sheet(title=title)
        for col_idx, (_, header) in enumerate(cols, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="left")

        for row_idx, (_, rec) in enumerate(df.iterrows(), start=2):
            for col_idx, (key, _) in enumerate(cols, start=1):
                val = rec.get(key, "")
                if pd.isna(val):
                    val = ""
                elif isinstance(val, float):
                    val = round(val, 2)
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                if highlight_fill is not None:
                    cell.fill = highlight_fill

        for col_idx in range(1, len(cols) + 1):
            col_letter = get_column_letter(col_idx)
            max_len = max(
                len(str(ws.cell(row=r, column=col_idx).value or ""))
                for r in range(1, min(len(df) + 2, 200))
            )
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 42)
        ws.freeze_panes = "A2"

    write_table_sheet(
        "Preiserhöhungen",
        result.increased,
        [
            ("sku", "Artikelnummer"),
            ("ean_fixed", "EAN"),
            ("name", "Artikelname"),
            ("price_old", "EK Alt (€)"),
            ("price_new", "EK Neu (€)"),
            ("diff_eur", "Diff (€)"),
            ("diff_pct", "Diff (%)"),
            ("vk_new_rec", "Empf. VK Brutto (€)"),
            ("anomaly_reason", "Warnung"),
        ],
        highlight_fill=red_fill,
    )

    write_table_sheet(
        "Datenfehler & Warnungen",
        result.anomalies,
        [
            ("sku", "Artikelnummer"),
            ("name", "Artikelname"),
            ("price_old", "EK Alt (€)"),
            ("price_new", "EK Neu (€)"),
            ("diff_pct", "Diff (%)"),
            ("anomaly_reason", "Erkannter Fehler"),
        ],
        highlight_fill=amber_fill,
    )

    write_table_sheet(
        "Preissenkungen",
        result.decreased,
        [
            ("sku", "Artikelnummer"),
            ("name", "Artikelname"),
            ("price_old", "EK Alt (€)"),
            ("price_new", "EK Neu (€)"),
            ("diff_eur", "Diff (€)"),
            ("diff_pct", "Diff (%)"),
        ],
        highlight_fill=green_fill,
    )

    write_table_sheet(
        "Neue Artikel",
        result.new_items,
        [
            ("sku", "Artikelnummer"),
            ("ean_fixed", "EAN"),
            ("name", "Artikelname"),
            ("price_new", "EK Neu (€)"),
            ("vk_new_rec", "Empf. VK Brutto (€)"),
            ("stock_new", "Bestand"),
        ],
    )

    write_table_sheet(
        "Entfallene Artikel",
        result.removed_items,
        [
            ("sku", "Artikelnummer"),
            ("ean", "EAN"),
            ("name", "Artikelname"),
            ("price_old", "Letzter EK (€)"),
        ],
    )

    if len(result.ean_issues) > 0:
        write_table_sheet(
            "EAN-Probleme",
            result.ean_issues,
            [
                ("sku", "Artikelnummer"),
                ("name", "Artikelname"),
                ("ean", "EAN Original"),
                ("ean_fixed", "EAN Repariert"),
                ("ean_issue", "Problem"),
            ],
            highlight_fill=amber_fill,
        )

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def build_negotiation_email(
    result: AnalysisResult,
    supplier_name: str = "Lieferant",
    contact_name: str = "",
    sender_name: str = "Ihr Einkaufsteam",
    min_increase_pct: float = 5.0,
    language: str = "de",
    max_rows: int = 12,
) -> tuple[str, str]:
    """Generate a factual, ready-to-send supplier negotiation / price-query email."""
    clean_inc = result.increased[
        (~result.increased["is_anomaly"]) & (result.increased["diff_pct"] >= min_increase_pct)
    ].head(max_rows)
    anomalies = result.anomalies.head(5)

    lines = []
    for _, row in clean_inc.iterrows():
        sku = row["sku"]
        name = (row["name"] or "")[:45]
        p_old = f"{row['price_old']:.2f}".replace(".", ",") if language == "de" else f"{row['price_old']:.2f}"
        p_new = f"{row['price_new']:.2f}".replace(".", ",") if language == "de" else f"{row['price_new']:.2f}"
        pct = f"+{row['diff_pct']:.1f} %"
        lines.append(f"- {sku} | {name}: {p_old} € → {p_new} € ({pct})")

    anomaly_lines = []
    for _, row in anomalies.iterrows():
        sku = row["sku"]
        name = (row["name"] or "")[:40]
        anomaly_lines.append(f"- {sku} ({name}): {row['anomaly_reason']}")

    if language == "en":
        subject = f"Price list update review – {supplier_name} ({len(clean_inc)} notable increases)"
        greeting = f"Dear {contact_name}," if contact_name else f"Dear {supplier_name} team,"
        body_parts = [
            greeting,
            "",
            "Thank you for sending your latest price list. During our automated comparison against the previous list, we noticed several significant price increases:",
            "",
            *lines,
            "",
        ]
        if anomaly_lines:
            body_parts.extend(
                [
                    "In addition, the following entries look like possible formatting or typo errors – could you please verify them?",
                    "",
                    *anomaly_lines,
                    "",
                ]
            )
        body_parts.extend(
            [
                "As a regular partner, we would appreciate a brief explanation of these adjustments and whether we can agree on transitional pricing or volume tiers for the top items listed above.",
                "",
                "Best regards,",
                sender_name,
            ]
        )
        return subject, "\n".join(body_parts)

    subject = f"Rückfrage zur aktuellen Preisliste – {supplier_name} ({len(clean_inc)} deutliche Erhöhungen)"
    greeting = f"Hallo {contact_name}," if contact_name else f"Sehr geehrtes {supplier_name}-Team,"
    body_parts = [
        greeting,
        "",
        "vielen Dank für die Zusendung Ihrer aktuellen Preisliste. Beim automatischen Abgleich mit der vorherigen Liste sind uns bei einigen Artikeln deutliche Preisanpassungen aufgefallen:",
        "",
        *lines,
        "",
    ]
    if anomaly_lines:
        body_parts.extend(
            [
                "Zudem wirken folgende Positionen wie mögliche Export- oder Kommafehler – könnten Sie diese bitte kurz prüfen?",
                "",
                *anomaly_lines,
                "",
            ]
        )
    body_parts.extend(
        [
            "Da wir diese Artikel regelmäßig bei Ihnen beziehen, wären wir für eine kurze Rückmeldung dankbar, ob bei den genannten Positionen eine Staffelregelung oder Übergangsfrist möglich ist.",
            "",
            "Viele Grüße",
            sender_name,
        ]
    )
    return subject, "\n".join(body_parts)
