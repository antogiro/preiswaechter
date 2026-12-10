"""Generate two realistic German supplier Excel price lists for instant 1-click demo testing."""

from __future__ import annotations

from pathlib import Path

import pandas as pd


def generate_demo_files(output_dir: Path | None = None) -> tuple[Path, Path]:
    if output_dir is None:
        output_dir = Path(__file__).resolve().parent.parent / "demo_data"
    output_dir.mkdir(parents=True, exist_ok=True)

    # Valid EAN-13 examples + intentional bugs in new list
    base_items = [
        ("ML-1001", "4006381333931", "Edelstahl-Thermoskanne 1,0L Matt-Schwarz", 11.40, 120),
        ("ML-1002", "4006381333948", "Edelstahl-Thermoskanne 0,5L Silber", 8.90, 85),
        ("ML-1003", "0012345678905", "Keramik-Kaffeebecher Nordic 350ml", 3.20, 240),
        ("ML-1004", "4006381333955", "Bambus-Schneidebrett XL mit Saftrille", 9.50, 64),
        ("ML-1005", "4006381333962", "Vakuum-Frischhaltedosen Set (5-teilig)", 14.80, 42),
        ("ML-1006", "4006381333979", "Silikon-Backmatte Antihaft 40x30cm", 4.10, 190),
        ("ML-1007", "4006381333986", "Gusseisen-Bräter 26cm Induktion", 34.50, 18),
        ("ML-1008", "4006381333993", "Küchenwaage Digital 5kg Edelstahl", 7.60, 73),
        ("ML-1009", "4006381334006", "Salatbesteck Olivenholz 30cm", 6.20, 55),
        ("ML-1010", "4006381334013", "French Press Kaffeebereiter 800ml Glas", 12.90, 90),
        ("ML-1011", "4006381334020", "Milchaufschäumer Elektrisch Induktion", 21.00, 31),
        ("ML-1012", "4006381334037", "Gewürzmühle Keramikmahlwerk 2er-Set", 10.40, 110),
        ("ML-1013", "4006381334044", "Messerblock Akazienholz 6-teilig", 28.90, 22),
        ("ML-1014", "4006381334051", "Brotkasten Metall Cremeweiß Retro", 16.50, 40),
        ("ML-1015", "4006381334068", "Teekanne Gusseisen 1,2L mit Sieb", 19.80, 27),
        ("ML-1016", "4006381334075", "Eiswürfelform Silikon XXL 6er-Würfel", 2.95, 310),
        ("ML-1017", "4006381334082", "Servierplatte Schiefer 35x25cm", 5.80, 95),
        ("ML-1018", "4006381334099", "Pfannenwender Silikon Hitzebeständig", 2.40, 200),
        ("ML-1019", "4006381334105", "Nudelsieb Edelstahl 24cm Standfuß", 6.90, 68),
        ("ML-1020", "4006381334112", "Trinkflasche Tritan BPA-frei 750ml", 5.50, 150),
        ("ML-1021", "4006381334129", "Lunchbox Edelstahl 1200ml Auslaufsicher", 13.20, 77),
        ("ML-1022", "4006381334136", "Kork-Untersetzer Set (6 Stück)", 3.10, 180),
        ("ML-1023", "4006381334143", "Zitruspresse Hebelarm Aluminium", 17.40, 29),
        ("ML-1024", "4006381334150", "Öl- und Essigspender Glas 2x250ml", 8.20, 60),
    ]

    old_rows = []
    for sku, ean, name, price, stock in base_items:
        old_rows.append(
            {
                "Art.-Nr.": sku,
                "EAN-13": ean,
                "Bezeichnung": name,
                "EK Netto (€)": f"{price:.2f}".replace(".", ","),
                "Lagerbestand": stock,
            }
        )

    # New list with realistic increases, decreases, anomalies, EAN corruption, stockouts, new & removed
    new_rows = []
    price_changes = {
        "ML-1001": 12.90,   # +13.2%
        "ML-1002": 9.80,    # +10.1%
        "ML-1003": 3.55,    # +10.9% + EAN missing leading zero!
        "ML-1004": 11.40,   # +20.0%
        "ML-1005": 1480.00, # DECIMAL SHIFT TYPO! (14.80 -> 1480.00)
        "ML-1007": 41.90,   # +21.4%
        "ML-1008": 7.10,    # -6.6% (cheaper)
        "ML-1010": 14.50,   # +12.4%
        "ML-1011": 23.90,   # +13.8%
        "ML-1012": 0.00,    # ZERO-PRICE EXPORT BUG!
        "ML-1013": 33.90,   # +17.3%
        "ML-1014": 17.90,   # +8.5%
        "ML-1015": 18.20,   # -8.1% (cheaper)
        "ML-1019": 7.45,    # +8.0%
        "ML-1021": 15.10,   # +14.4%
        "ML-1023": 19.90,   # +14.4%
    }
    removed_skus = {"ML-1016", "ML-1022"}
    stockout_skus = {"ML-1004", "ML-1011", "ML-1023"}

    for sku, ean, name, price, stock in base_items:
        if sku in removed_skus:
            continue
        new_price = price_changes.get(sku, price)
        new_stock = 0 if sku in stockout_skus else max(5, stock - 12)
        new_ean = ean
        if sku == "ML-1003":
            new_ean = ean[1:]  # Classic Excel bug: leading '0' stripped -> 12 digits
        elif sku == "ML-1009":
            new_ean = "4,00638E+12"  # Classic Excel scientific notation corruption

        new_rows.append(
            {
                "Art.-Nr.": sku,
                "EAN-13": new_ean,
                "Bezeichnung": name,
                "EK Netto (€)": f"{new_price:.2f} €".replace(".", ","),
                "Lagerbestand": "nicht lieferbar" if new_stock == 0 else new_stock,
            }
        )

    # Add 3 new products
    new_rows.extend(
        [
            {
                "Art.-Nr.": "ML-1025",
                "EAN-13": "4006381334167",
                "Bezeichnung": "Matcha-Set Keramikschale & Bambusbesen",
                "EK Netto (€)": "15,90 €",
                "Lagerbestand": 90,
            },
            {
                "Art.-Nr.": "ML-1026",
                "EAN-13": "4006381334174",
                "Bezeichnung": "Airfryer Silikon-Einsatz 2er-Set",
                "EK Netto (€)": "4,80 €",
                "Lagerbestand": 210,
            },
            {
                "Art.-Nr.": "ML-1027",
                "EAN-13": "4006381334181",
                "Bezeichnung": "Isolierbecher To-Go 400ml Auslaufsicher",
                "EK Netto (€)": "7,95 €",
                "Lagerbestand": 140,
            },
        ]
    )

    old_path = output_dir / "lieferant_alt_oktober.xlsx"
    new_path = output_dir / "lieferant_neu_dezember.xlsx"

    pd.DataFrame(old_rows).to_excel(old_path, index=False)
    pd.DataFrame(new_rows).to_excel(new_path, index=False)

    # Also generate a competing wholesaler B list for the Multi-Supplier Best-Price Finder demo
    sup_b_prices = {
        "4006381333931": 11.20,  # Cheaper than A (12.90)
        "4006381333948": 10.10,  # More expensive than A (9.80)
        "0012345678905": 2.95,   # Cheaper than A (3.55)
        "4006381333955": 9.90,   # Cheaper than A (11.40)
        "4006381333979": 4.40,   # More expensive than A (4.10)
        "4006381333986": 36.50,  # Cheaper than A (41.90)
        "4006381333993": 7.50,   # More expensive than A (7.10)
        "4006381334013": 13.10,  # Cheaper than A (14.50)
        "4006381334020": 21.80,  # Cheaper than A (23.90)
        "4006381334044": 29.50,  # Cheaper than A (33.90)
        "4006381334051": 18.40,  # More expensive than A (17.90)
        "4006381334068": 19.20,  # More expensive than A (18.20)
        "4006381334105": 6.80,   # Cheaper than A (7.45)
        "4006381334129": 13.50,  # Cheaper than A (15.10)
        "4006381334143": 17.90,  # Cheaper than A (19.90)
        "4006381334150": 8.60,   # More expensive than A (8.20)
    }
    sup_b_rows = []
    for idx, (sku, ean, name, _, stock) in enumerate(base_items, start=1):
        if ean not in sup_b_prices:
            continue
        sup_b_rows.append(
            {
                "GH-Nummer": f"GN-{5000 + idx}",
                "GTIN": ean,
                "Produkt": name,
                "Einkaufspreis Netto": f"{sup_b_prices[ean]:.2f}".replace(".", ","),
                "Verfügbar": stock + 25,
            }
        )
    sup_b_path = output_dir / "grosshandel_nord_b.xlsx"
    pd.DataFrame(sup_b_rows).to_excel(sup_b_path, index=False)

    return old_path, new_path


if __name__ == "__main__":
    p1, p2 = generate_demo_files()
    print(f"Generated demo files:\n  {p1}\n  {p2}")
