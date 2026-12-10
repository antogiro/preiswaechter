"""End-to-end smoke test for PreisWächter core modules."""

from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core.analyzer import (
    ColumnMapping,
    MarginConfig,
    SupplierInput,
    compare_suppliers_by_ean,
    run_analysis,
)
from core.exporter import (
    build_best_price_excel,
    build_excel_report,
    build_jtl_ek_csv,
    build_jtl_vk_csv,
    build_negotiation_email,
    build_platform_export_csv,
)
from core.parser import guess_columns, load_supplier_file
from scripts.generate_demo_data import generate_demo_files


def main() -> None:
    old_path, new_path = generate_demo_files(ROOT / "demo_data")
    old_parsed = load_supplier_file(old_path.read_bytes(), old_path.name)
    new_parsed = load_supplier_file(new_path.read_bytes(), new_path.name)

    og = guess_columns(list(old_parsed.df.columns))
    ng = guess_columns(list(new_parsed.df.columns))
    assert og["sku"] == "Art.-Nr.", f"Unexpected SKU guess: {og}"
    assert og["price"] == "EK Netto (€)", f"Unexpected price guess: {og}"
    assert og["ean"] == "EAN-13", f"Unexpected EAN guess: {og}"

    res = run_analysis(
        old_parsed.df,
        new_parsed.df,
        ColumnMapping(og["sku"], og["price"], og["name"], og["ean"], og["stock"]),
        ColumnMapping(ng["sku"], ng["price"], ng["name"], ng["ean"], ng["stock"]),
        MarginConfig(),
    )

    s = res.summary
    assert s["increased_count"] >= 10, s
    assert s["anomaly_count"] == 2, f"Expected 2 anomalies (100x typo + 0 EUR), got {s}"
    assert s["ean_issue_count"] == 2, f"Expected 2 EAN issues, got {s}"
    assert s["new_count"] == 3, s
    assert s["removed_count"] == 2, s
    assert s["stockout_count"] == 3, s

    ek_csv = build_jtl_ek_csv(res, supplier_name="Demo GmbH", exclude_anomalies=True, use_fixed_ean=True)
    vk_csv = build_jtl_vk_csv(res, exclude_anomalies=True, only_increased=True, use_fixed_ean=True)
    xlsx = build_excel_report(res, supplier_name="Demo GmbH")
    subj, body = build_negotiation_email(res, supplier_name="Demo GmbH", language="de")

    assert b"0012345678905" in ek_csv, "Leading-zero EAN auto-fix failed!"
    assert b"ML-1005" not in ek_csv, "Anomaly ML-1005 should be excluded from EK CSV!"
    assert len(vk_csv) > 100
    assert len(xlsx) > 3000
    assert "Rückfrage" in subj and "ML-1007" in body

    # Test all 4 platform exports
    for plat in ("JTL-Ameise", "Shopify", "Shopware 6", "Billbee"):
        p_bytes, p_fname = build_platform_export_csv(res, platform=plat, supplier_name="Demo GmbH")
        assert len(p_bytes) > 100 and p_fname.endswith(".csv"), f"Platform export failed: {plat}"

    # Test Multi-Supplier Best-Price Finder (including leading-zero EAN auto-repair matching!)
    sup_b_path = ROOT / "demo_data" / "grosshandel_nord_b.xlsx"
    sup_b_parsed = load_supplier_file(sup_b_path.read_bytes(), sup_b_path.name)
    bg = guess_columns(list(sup_b_parsed.df.columns))
    bp = compare_suppliers_by_ean(
        [
            SupplierInput("Lieferant A", new_parsed.df, ng["ean"], ng["price"], ng["sku"], ng["name"], ng["stock"]),
            SupplierInput("Großhandel Nord B", sup_b_parsed.df, bg["ean"], bg["price"], bg["sku"], bg["name"], bg["stock"]),
        ],
        est_units_per_month=20,
    )
    assert bp.summary["matched_eans"] >= 15, f"Expected >=15 matched EANs, got {bp.summary}"
    assert "0012345678905" in set(bp.matched_only["EAN"]), "Auto-repaired leading-zero EAN should match across suppliers!"
    assert bp.summary["annual_savings_eur"] > 1000, bp.summary
    bp_xlsx = build_best_price_excel(bp.matched_only)
    assert len(bp_xlsx) > 2000

    # Verify EK cascading discount chain (Rabatt 1 & Rabatt 2)
    from core.analyzer import apply_ek_discounts
    d_cfg = MarginConfig(ek_discount1_pct=20.0, ek_discount2_pct=5.0)
    assert apply_ek_discounts(100.0, d_cfg) == 76.0, "Cascading EK discount calculation failed!"

    # Verify pdfplumber is available
    import pdfplumber
    assert pdfplumber is not None

    print("SMOKE_TEST_PASSED:", s)
    print("BEST_PRICE_PASSED:", bp.summary)


if __name__ == "__main__":
    main()
