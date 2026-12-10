"""PreisWächter – Lieferanten-Preis- & Margen-Intelligenz für JTL & Onlinehändler."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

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
    build_jtl_vk_csv,
    build_negotiation_email,
    build_platform_export_csv,
)
from core.parser import guess_columns, load_supplier_file
from core.storage import (
    add_waitlist_entry,
    delete_profile,
    get_waitlist_count,
    list_profiles,
    load_profile,
    save_profile,
    send_anonymous_event,
)
from scripts.generate_demo_data import generate_demo_files

st.set_page_config(
    page_title="PreisWächter – Lieferanten-Preis- & Margen-Check",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Subtle custom polish
st.markdown(
    """
    <style>
    .block-container { padding-top: 3.5rem; padding-bottom: 3rem; }
    .hero-badge {
        display: inline-block;
        background: #EFF6FF;
        color: #1D4ED8;
        border: 1px solid #BFDBFE;
        border-radius: 999px;
        padding: 4px 12px;
        font-size: 0.82rem;
        font-weight: 600;
        margin-bottom: 0.5rem;
    }
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 14px 16px;
        min-height: 118px;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
    }
    .kpi-label { font-size: 0.8rem; color: #64748B; margin-bottom: 2px; }
    .kpi-value { font-size: 1.55rem; font-weight: 700; color: #0F172A; }
    .kpi-sub { font-size: 0.78rem; color: #475569; margin-top: 2px; }
    .kpi-red .kpi-value { color: #DC2626; }
    .kpi-amber .kpi-value { color: #D97706; }
    .kpi-green .kpi-value { color: #16A34A; }
    </style>
    """,
    unsafe_allow_html=True,
)


def _get_webhook_url() -> str | None:
    try:
        return st.secrets.get("WAITLIST_WEBHOOK_URL", None)
    except Exception:
        return None


def _track_once(event_key: str, message: str) -> None:
    """Send an anonymous event ping at most once per browser session."""
    seen = st.session_state.setdefault("_tracked_events", set())
    if event_key not in seen:
        seen.add(event_key)
        send_anonymous_event(message, webhook_url=_get_webhook_url())


_track_once("visit", "👀 Neuer Besucher auf PreisWächter")


def _kpi_card(label: str, value: str, sub: str = "", tone: str = "") -> str:
    tone_cls = f"kpi-{tone}" if tone else ""
    return (
        f'<div class="kpi-card {tone_cls}">'
        f'<div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value}</div>'
        f'<div class="kpi-sub">{sub}</div>'
        f"</div>"
    )


def _render_waitlist_box(form_key: str) -> None:
    """Render the beta waitlist signup box with optional Streamlit Secrets webhook forwarding."""
    st.divider()
    with st.container(border=True):
        st.subheader("⚡ Bald verfügbar: Vollautomatischer Preis-Alarm per E-Mail (39 €/Mo)")
        st.write(
            "Keine Lust, jede Woche Listen hochzuladen? Leite deine Lieferanten-Mails künftig einfach an deine "
            "persönliche PreisWächter-Adresse weiter – du bekommst den fertigen Report + Import-CSV automatisch zurück."
        )
        with st.form(form_key, clear_on_submit=True):
            wc1, wc2, wc3, wc4 = st.columns([2.0, 1.2, 1.1, 1.3])
            with wc1:
                wl_email = st.text_input("Geschäftliche E-Mail", placeholder="einkauf@meinshop.de")
            with wc2:
                wl_erp = st.selectbox("Warenwirtschaft", ["JTL-Wawi", "Shopify", "Shopware 6", "Billbee", "Plentymarkets", "Andere"])
            with wc3:
                wl_count = st.selectbox("Anzahl Lieferanten", ["1–3", "4–10", "11–30", "30+"])
            with wc4:
                st.write("")
                st.write("")
                submitted = st.form_submit_button("Beta-Zugang", type="primary", width="stretch")
            if submitted:
                if "@" in wl_email and "." in wl_email:
                    webhook_url = None
                    try:
                        webhook_url = st.secrets.get("WAITLIST_WEBHOOK_URL", None)
                    except Exception:
                        webhook_url = None
                    add_waitlist_entry(wl_email, wl_erp, wl_count, webhook_url=webhook_url)
                    st.success(f"Danke! Du bist auf der Beta-Liste ({get_waitlist_count()} Interessenten registriert).")
                else:
                    st.error("Bitte gib eine gültige E-Mail-Adresse ein.")
    st.caption("Hinweis: PreisWächter verarbeitet hochgeladene Preislisten ausschließlich temporär im Arbeitsspeicher. Keine Anlage von Benutzerkonten erforderlich.")


def _select_col(label: str, options: list[str], default: str | None, allow_none: bool, key: str) -> str | None:
    choices = (["— Keine —"] + options) if allow_none else options
    idx = 0
    if default and default in choices:
        idx = choices.index(default)
    picked = st.selectbox(label, choices, index=idx, key=key)
    return None if picked == "— Keine —" else picked


# --- Sidebar: Profiles & Margin Simulator ---
with st.sidebar:
    st.title("🛡️ PreisWächter")
    st.caption("Lieferanten-Preis- & Margen-Intelligenz")

    st.subheader("1. Lieferanten-Profil")
    profiles = list_profiles()
    selected_profile_name = st.selectbox(
        "Gespeichertes Profil laden",
        ["— Neu / Manuell —"] + profiles,
        key="profile_selector",
    )
    loaded_profile = load_profile(selected_profile_name) if selected_profile_name != "— Neu / Manuell —" else None

    supplier_name = st.text_input(
        "Lieferantenname",
        value=(loaded_profile.get("supplier_name", selected_profile_name) if loaded_profile else "Muster-Lieferant GmbH"),
    )

    if loaded_profile and st.button("Profil löschen", width="stretch"):
        delete_profile(selected_profile_name)
        st.success(f"Profil '{selected_profile_name}' gelöscht.")
        st.rerun()

    st.divider()
    st.subheader("2. Margen- & VK-Kalkulator")
    st.caption("Berechnet automatisch neue Verkaufspreise (VK Brutto) bei EK-Erhöhungen.")

    target_margin = st.slider(
        "Ziel-Marge netto (%)",
        min_value=5.0,
        max_value=70.0,
        value=float(loaded_profile.get("target_margin_pct", 35.0)) if loaded_profile else 35.0,
        step=1.0,
    )
    mp_fee = st.slider(
        "Marktplatz- / Zahlungsgebühr (%)",
        min_value=0.0,
        max_value=30.0,
        value=float(loaded_profile.get("marketplace_fee_pct", 15.0)) if loaded_profile else 15.0,
        step=0.5,
    )
    shipping_net = st.number_input(
        "Versand & Handling netto (€)",
        min_value=0.0,
        max_value=50.0,
        value=float(loaded_profile.get("shipping_cost_net", 4.50)) if loaded_profile else 4.50,
        step=0.50,
    )
    vat_pct = st.selectbox(
        "MwSt.-Satz (%)",
        [19.0, 7.0, 0.0],
        index=0,
    )
    rounding_mode = st.selectbox(
        "Psychologische VK-Rundung",
        [".90", ".99", ".95", "none"],
        index=0,
    )
    prices_are_gross = st.checkbox("Lieferantenpreise sind bereits Brutto", value=False)
    dc_r1, dc_r2 = st.columns(2)
    with dc_r1:
        ek_discount1 = st.number_input(
            "EK-Rabatt 1 (%)",
            min_value=0.0,
            max_value=80.0,
            value=float(loaded_profile.get("ek_discount1_pct", 0.0)) if loaded_profile else 0.0,
            step=1.0,
        )
    with dc_r2:
        ek_discount2 = st.number_input(
            "EK-Rabatt 2 (%)",
            min_value=0.0,
            max_value=80.0,
            value=float(loaded_profile.get("ek_discount2_pct", 0.0)) if loaded_profile else 0.0,
            step=1.0,
        )
    if ek_discount1 > 0 or ek_discount2 > 0:
        st.caption(f"Rabattkette aktiv: Listen-EK − {ek_discount1:.1f} % − {ek_discount2:.1f} % = EK Netto")

    st.divider()
    st.subheader("3. Datenfehler-Sensitivität")
    anomaly_up = st.slider("Warnung ab Preissprung (+%)", 50, 500, 200, step=25)
    anomaly_down = st.slider("Warnung ab Preissturz (-%)", -95, -30, -65, step=5)


# --- Header & Mode Selector ---
st.markdown('<div class="hero-badge">🔒 100 % im Arbeitsspeicher – Excel, CSV & PDF-Preislisten werden nicht gespeichert</div>', unsafe_allow_html=True)
st.title("Lieferanten-Preislisten prüfen, Marge schützen & Bestpreise finden")
st.write(
    "Unterstützt **Excel, CSV & PDF-Tabellen** sowie fertige Exporte für **JTL-Ameise, Shopify, Shopware 6 & Billbee**."
)

app_mode = st.segmented_control(
    "Modus wählen",
    ["📈 Preis-Wächter (Alt vs. Neu)", "🏆 Multi-Lieferanten Bestpreis-Finder"],
    default="📈 Preis-Wächter (Alt vs. Neu)",
    label_visibility="collapsed",
)

# ==============================================================================
# MODE 2: MULTI-SUPPLIER BEST-PRICE FINDER
# ==============================================================================
if app_mode == "🏆 Multi-Lieferanten Bestpreis-Finder":
    st.subheader("🏆 Multi-Lieferanten Bestpreis-Finder (über EAN-13)")
    st.write(
        "Lade die Preislisten von **2 bis 6 Großhändlern** (Excel, CSV oder PDF) hoch. "
        "PreisWächter matcht automatisch über die EAN-13 (inkl. Nullen-Reparatur) und zeigt dir, "
        "**wo du jeden Artikel am günstigsten einkaufst**."
    )

    if "use_multi_demo" not in st.session_state:
        st.session_state["use_multi_demo"] = False

    mc_up, mc_btn = st.columns([3, 1.3])
    with mc_up:
        multi_uploads = st.file_uploader(
            "📄 2 oder mehr Lieferantenlisten hochladen (Excel / CSV / PDF)",
            type=["xlsx", "xls", "csv", "pdf"],
            accept_multiple_files=True,
            key="multi_files",
        )
    with mc_btn:
        st.write("")
        st.write("")
        if st.button("🚀 Demo: 2 Großhändler", type="primary", width="stretch"):
            st.session_state["use_multi_demo"] = True
            _track_once("demo_multi", "🚀 Demo gestartet (Bestpreis-Finder)")
        if st.session_state["use_multi_demo"] and st.button("Demo zurücksetzen", width="stretch", key="reset_multi"):
            st.session_state["use_multi_demo"] = False
            st.rerun()

    raw_supplier_files: list[tuple[str, bytes, str]] = []
    if multi_uploads and len(multi_uploads) >= 2:
        st.session_state["use_multi_demo"] = False
        exts = ", ".join(sorted({Path(uf.name).suffix.lower() for uf in multi_uploads}))
        _track_once("upload_multi", f"📂 Echte Listen hochgeladen (Bestpreis-Finder: {len(multi_uploads)} Dateien, {exts})")
        for uf in multi_uploads:
            clean_label = Path(uf.name).stem.replace("_", " ").title()
            raw_supplier_files.append((clean_label, uf.getvalue(), uf.name))
    elif st.session_state["use_multi_demo"]:
        demo_dir = Path(__file__).resolve().parent / "demo_data"
        p_a = demo_dir / "lieferant_neu_dezember.xlsx"
        p_b = demo_dir / "grosshandel_nord_b.xlsx"
        if not p_a.exists() or not p_b.exists():
            generate_demo_files(demo_dir)
        raw_supplier_files = [
            ("Muster-Lieferant A", p_a.read_bytes(), p_a.name),
            ("Großhandel Nord B", p_b.read_bytes(), p_b.name),
        ]
        st.info("Demo aktiv: **Muster-Lieferant A** vs. **Großhandel Nord B** (16 gemeinsame EAN-Artikel).")
    else:
        st.info("Lade mindestens **2 Lieferantenlisten** hoch oder klicke rechts auf **🚀 Demo: 2 Großhändler**.")
        st.stop()

    supplier_inputs: list[SupplierInput] = []
    with st.expander("⚙️ Spalten-Zuordnung je Lieferant prüfen", expanded=False):
        for idx, (label, fbytes, fname) in enumerate(raw_supplier_files):
            try:
                parsed = load_supplier_file(fbytes, fname)
            except Exception as exc:
                st.error(f"Fehler beim Einlesen von {fname}: {exc}")
                st.stop()
            g = guess_columns(list(parsed.df.columns))
            c_name, c_ean, c_price, c_title = st.columns(4)
            with c_name:
                sname = st.text_input(f"Lieferant {idx + 1}", value=label, key=f"ms_name_{idx}")
            with c_ean:
                ean_c = _select_col("EAN / GTIN*", list(parsed.df.columns), g["ean"] or g["sku"], False, f"ms_ean_{idx}")
            with c_price:
                price_c = _select_col("Einkaufspreis*", list(parsed.df.columns), g["price"], False, f"ms_price_{idx}")
            with c_title:
                name_c = _select_col("Artikelname", list(parsed.df.columns), g["name"], True, f"ms_title_{idx}")
            supplier_inputs.append(
                SupplierInput(
                    supplier_name=sname,
                    df=parsed.df,
                    ean_col=ean_c,
                    price_col=price_c,
                    sku_col=g["sku"],
                    name_col=name_c,
                    stock_col=g["stock"],
                )
            )

    est_units_bp = st.slider("Geschätzte Einkaufsmenge pro Artikel / Monat", 1, 500, 20, step=5)
    bp_res = compare_suppliers_by_ean(supplier_inputs, est_units_per_month=est_units_bp)
    bs = bp_res.summary

    bk1, bk2, bk3, bk4 = st.columns(4)
    bk1.markdown(_kpi_card("Gemeinsame EANs", str(bs["matched_eans"]), f"von {bs['total_eans']} EANs gesamt"), unsafe_allow_html=True)
    bk2.markdown(_kpi_card("Artikel mit Sparpotenzial", str(bs["savings_items"]), f"Ø {bs['avg_savings_pct']:.1f} % günstiger", "green"), unsafe_allow_html=True)
    bk3.markdown(_kpi_card("Ersparnis / Monat", f"{bs['monthly_savings_eur']:,.2f} €", f"bei {est_units_bp} Stk./Artikel", "green"), unsafe_allow_html=True)
    bk4.markdown(_kpi_card("Ersparnis / Jahr", f"{bs['annual_savings_eur']:,.2f} €", "direkter Einkaufs-Gewinn", "green"), unsafe_allow_html=True)

    st.write("")
    if len(bp_res.matched_only) == 0:
        st.warning("Keine übereinstimmenden EANs zwischen den hochgeladenen Listen gefunden. Prüfe ggf. die EAN-Spaltenzuordnung oben.")
    else:
        fig_bp = px.bar(
            bp_res.matched_only.head(20).sort_values("Ersparnis (%)", ascending=True),
            x="Ersparnis (%)",
            y="Artikelname",
            color="Günstigster Lieferant",
            hover_data=["EAN", "Bestpreis (€)", "Ersparnis (€)"],
            title="Top-Sparpotenziale nach Artikel (günstigster Lieferant je EAN)",
            orientation="h",
            height=max(320, min(600, len(bp_res.matched_only.head(20)) * 28 + 120)),
        )
        fig_bp.update_layout(margin=dict(l=10, r=10, t=45, b=10))
        st.plotly_chart(fig_bp, width="stretch")

        st.dataframe(
            bp_res.matched_only,
            width="stretch",
            hide_index=True,
            column_config={
                "Bestpreis (€)": st.column_config.NumberColumn(format="%.2f €"),
                "Ersparnis (€)": st.column_config.NumberColumn(format="%.2f €"),
                "Ersparnis (%)": st.column_config.NumberColumn(format="%.1f %%"),
            },
        )

        bp_excel = build_best_price_excel(bp_res.matched_only)
        st.download_button(
            "⬇️ Bestpreis-Einkaufsliste als Excel (.xlsx) herunterladen",
            data=bp_excel,
            file_name="preiswaechter_bestpreis_vergleich.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            on_click=_track_once,
            args=("dl_bp_excel", "⬇️ Export geladen: Bestpreis-Excel"),
        )
    _render_waitlist_box("waitlist_form_multi")
    st.stop()

# ==============================================================================
# MODE 1: PREIS-WÄCHTER (ALT VS. NEU)
# ==============================================================================
if "use_demo" not in st.session_state:
    st.session_state["use_demo"] = False

col_u1, col_u2, col_demo = st.columns([2, 2, 1.3])
with col_u1:
    old_upload = st.file_uploader("📄 Alte Preisliste (Excel / CSV / PDF)", type=["xlsx", "xls", "csv", "pdf"], key="old_file")
with col_u2:
    new_upload = st.file_uploader("📄 Neue Preisliste (Excel / CSV / PDF)", type=["xlsx", "xls", "csv", "pdf"], key="new_file")
with col_demo:
    st.write("")
    st.write("")
    if st.button("🚀 Demo-Listen laden", type="primary", width="stretch"):
        st.session_state["use_demo"] = True
        _track_once("demo_diff", "🚀 Demo gestartet (Preis-Wächter Alt vs. Neu)")
    if st.session_state["use_demo"] and st.button("Demo zurücksetzen", width="stretch"):
        st.session_state["use_demo"] = False
        st.rerun()

if old_upload and new_upload:
    st.session_state["use_demo"] = False
    old_bytes, old_name = old_upload.getvalue(), old_upload.name
    new_bytes, new_name = new_upload.getvalue(), new_upload.name
    ext_info = f"{Path(old_name).suffix.lower()} + {Path(new_name).suffix.lower()}"
    _track_once("upload_diff", f"📂 Echte Preislisten hochgeladen (Preis-Wächter: {ext_info})")
elif st.session_state["use_demo"]:
    demo_dir = Path(__file__).resolve().parent / "demo_data"
    p_old = demo_dir / "lieferant_alt_oktober.xlsx"
    p_new = demo_dir / "lieferant_neu_dezember.xlsx"
    if not p_old.exists() or not p_new.exists():
        p_old, p_new = generate_demo_files(demo_dir)
    old_bytes, old_name = p_old.read_bytes(), p_old.name
    new_bytes, new_name = p_new.read_bytes(), p_new.name
    st.info(
        "Demo aktiv: **lieferant_alt_oktober.xlsx** vs. **lieferant_neu_dezember.xlsx** "
        "(enthält echte Preiserhöhungen, einen 100x-Kommafehler, einen 0-€-Bug, kaputte EANs & Ausverkäufe)."
    )
else:
    st.info("Lade oben zwei Preislisten hoch oder klicke rechts auf **🚀 Demo-Listen laden**, um alle Funktionen sofort zu testen.")
    st.stop()

# --- Parse files ---
try:
    old_parsed = load_supplier_file(old_bytes, old_name)
    new_parsed = load_supplier_file(new_bytes, new_name)
except Exception as exc:
    st.error(f"Fehler beim Einlesen der Dateien: {exc}")
    st.stop()

# Optional Excel sheet picker
if len(old_parsed.sheet_names) > 1 or len(new_parsed.sheet_names) > 1:
    sc1, sc2 = st.columns(2)
    with sc1:
        if len(old_parsed.sheet_names) > 1:
            s_old = st.selectbox("Tabellenblatt (Alte Liste)", old_parsed.sheet_names)
            old_parsed = load_supplier_file(old_bytes, old_name, sheet_name=s_old)
    with sc2:
        if len(new_parsed.sheet_names) > 1:
            s_new = st.selectbox("Tabellenblatt (Neue Liste)", new_parsed.sheet_names)
            new_parsed = load_supplier_file(new_bytes, new_name, sheet_name=s_new)

# --- Column Mapping ---
old_guess = guess_columns(list(old_parsed.df.columns))
new_guess = guess_columns(list(new_parsed.df.columns))

if loaded_profile:
    for k in ("sku", "price", "name", "ean", "stock"):
        if loaded_profile.get(f"old_{k}") in old_parsed.df.columns:
            old_guess[k] = loaded_profile[f"old_{k}"]
        if loaded_profile.get(f"new_{k}") in new_parsed.df.columns:
            new_guess[k] = loaded_profile[f"new_{k}"]

with st.expander("⚙️ Spalten-Zuordnung prüfen & als Lieferanten-Profil speichern", expanded=False):
    mc1, mc2 = st.columns(2)
    with mc1:
        st.markdown(f"**Alte Liste:** `{old_name}` ({len(old_parsed.df)} Zeilen)")
        old_sku = _select_col("Artikelnummer / Schlüssel*", list(old_parsed.df.columns), old_guess["sku"], False, "o_sku")
        old_price = _select_col("Einkaufspreis (EK)*", list(old_parsed.df.columns), old_guess["price"], False, "o_price")
        old_name_col = _select_col("Artikelname (optional)", list(old_parsed.df.columns), old_guess["name"], True, "o_name")
        old_ean = _select_col("EAN / GTIN (optional)", list(old_parsed.df.columns), old_guess["ean"], True, "o_ean")
        old_stock = _select_col("Bestand (optional)", list(old_parsed.df.columns), old_guess["stock"], True, "o_stock")
    with mc2:
        st.markdown(f"**Neue Liste:** `{new_name}` ({len(new_parsed.df)} Zeilen)")
        new_sku = _select_col("Artikelnummer / Schlüssel*", list(new_parsed.df.columns), new_guess["sku"], False, "n_sku")
        new_price = _select_col("Einkaufspreis (EK)*", list(new_parsed.df.columns), new_guess["price"], False, "n_price")
        new_name_col = _select_col("Artikelname (optional)", list(new_parsed.df.columns), new_guess["name"], True, "n_name")
        new_ean = _select_col("EAN / GTIN (optional)", list(new_parsed.df.columns), new_guess["ean"], True, "n_ean")
        new_stock = _select_col("Bestand (optional)", list(new_parsed.df.columns), new_guess["stock"], True, "n_stock")

    if st.button("💾 Zuordnung & Margen-Regeln als Lieferanten-Profil speichern"):
        if supplier_name.strip():
            save_profile(
                supplier_name.strip(),
                {
                    "supplier_name": supplier_name.strip(),
                    "old_sku": old_sku,
                    "old_price": old_price,
                    "old_name": old_name_col,
                    "old_ean": old_ean,
                    "old_stock": old_stock,
                    "new_sku": new_sku,
                    "new_price": new_price,
                    "new_name": new_name_col,
                    "new_ean": new_ean,
                    "new_stock": new_stock,
                    "target_margin_pct": target_margin,
                    "marketplace_fee_pct": mp_fee,
                    "shipping_cost_net": shipping_net,
                    "ek_discount1_pct": ek_discount1,
                    "ek_discount2_pct": ek_discount2,
                },
            )
            st.success(f"Profil '{supplier_name.strip()}' gespeichert!")

# --- Run Analysis ---
margin_cfg = MarginConfig(
    target_margin_pct=target_margin,
    marketplace_fee_pct=mp_fee,
    vat_pct=vat_pct,
    shipping_cost_net=shipping_net,
    rounding_mode=rounding_mode,
    prices_are_gross=prices_are_gross,
    ek_discount1_pct=ek_discount1,
    ek_discount2_pct=ek_discount2,
)

result = run_analysis(
    old_df=old_parsed.df,
    new_df=new_parsed.df,
    old_map=ColumnMapping(old_sku, old_price, old_name_col, old_ean, old_stock),
    new_map=ColumnMapping(new_sku, new_price, new_name_col, new_ean, new_stock),
    margin_cfg=margin_cfg,
    anomaly_up_pct=float(anomaly_up),
    anomaly_down_pct=float(anomaly_down),
)
s = result.summary

# --- KPI Row ---
k1, k2, k3, k4, k5 = st.columns(5)
k1.markdown(
    _kpi_card("Preise gestiegen", str(s["increased_count"]), f"Ø +{s['avg_increase_pct']:.1f} % (ohne Ausreißer)", "red"),
    unsafe_allow_html=True,
)
k2.markdown(
    _kpi_card("Datenfehler / Ausreißer", str(s["anomaly_count"]), "Vor Import unbedingt prüfen!", "amber" if s["anomaly_count"] else "green"),
    unsafe_allow_html=True,
)
k3.markdown(
    _kpi_card("EAN-Probleme", str(s["ean_issue_count"]), "Fehlende Nullen & Excel-Schäden", "amber" if s["ean_issue_count"] else "green"),
    unsafe_allow_html=True,
)
k4.markdown(
    _kpi_card("Preise gesunken", str(s["decreased_count"]), "Marge verbessert sich", "green"),
    unsafe_allow_html=True,
)
k5.markdown(
    _kpi_card("Neu / Entfallen / Leer", f"{s['new_count']} / {s['removed_count']} / {s['stockout_count']}", "Sortiments- & Bestandsänderungen"),
    unsafe_allow_html=True,
)

st.write("")

# --- Main Tabs ---
tab_diff, tab_margin, tab_quality, tab_email, tab_export, tab_catalog = st.tabs(
    [
        "📈 Preis-Diff & Inflation",
        "🛡️ Margen-Schutz & VK-Simulator",
        f"🚨 Datenfehler & EAN-Doktor ({s['anomaly_count'] + s['ean_issue_count']})",
        "✉️ Verhandlungs-E-Mail",
        "📦 JTL-Ameise & Excel-Exports",
        f"🆕 Sortiment & Ausverkäufe ({s['new_count'] + s['removed_count'] + s['stockout_count']})",
    ]
)

with tab_diff:
    st.subheader("Preisänderungen im Detail")
    clean_changes = result.merged[
        result.merged["status"].isin(["Gestiegen", "Gesunken"]) & (~result.merged["is_anomaly"])
    ]
    if len(clean_changes) > 0:
        fig = px.bar(
            clean_changes.sort_values("diff_pct", ascending=True),
            x="diff_pct",
            y="sku",
            color="status",
            color_discrete_map={"Gestiegen": "#EF4444", "Gesunken": "#22C55E"},
            hover_data=["name", "price_old", "price_new", "diff_eur"],
            labels={"diff_pct": "Preisänderung (%)", "sku": "Artikelnummer", "status": "Status"},
            title="Preisänderungen je Artikel (ohne extreme Lieferanten-Fehler)",
            orientation="h",
            height=max(320, min(650, len(clean_changes) * 26 + 120)),
        )
        fig.update_layout(margin=dict(l=10, r=10, t=45, b=10), legend_title_text="")
        st.plotly_chart(fig, width="stretch")

    fc1, fc2 = st.columns([2, 1.5])
    with fc1:
        status_filter = st.multiselect(
            "Status filtern",
            ["Gestiegen", "Gesunken", "Unverändert", "Neu", "Entfallen"],
            default=["Gestiegen", "Gesunken"],
        )
    with fc2:
        search_q = st.text_input("🔎 Artikelnummer oder Name suchen", placeholder="z. B. ML-1007 oder Thermoskanne")

    view_df = result.merged[result.merged["status"].isin(status_filter)].copy()
    if search_q.strip():
        q = search_q.strip().lower()
        view_df = view_df[
            view_df["sku"].str.lower().str.contains(q, na=False)
            | view_df["name"].str.lower().str.contains(q, na=False)
            | view_df["ean"].str.lower().str.contains(q, na=False)
        ]
    display_cols = ["sku", "name", "price_old", "price_new", "diff_eur", "diff_pct", "status", "anomaly_reason"]
    st.dataframe(
        view_df[display_cols].rename(
            columns={
                "sku": "Artikelnummer",
                "name": "Artikelname",
                "price_old": "EK Alt (€)",
                "price_new": "EK Neu (€)",
                "diff_eur": "Diff (€)",
                "diff_pct": "Diff (%)",
                "status": "Status",
                "anomaly_reason": "Warnung",
            }
        ),
        width="stretch",
        hide_index=True,
        column_config={
            "Artikelname": st.column_config.TextColumn(width="medium"),
            "EK Alt (€)": st.column_config.NumberColumn(format="%.2f €"),
            "EK Neu (€)": st.column_config.NumberColumn(format="%.2f €"),
            "Diff (€)": st.column_config.NumberColumn(format="%+.2f €"),
            "Diff (%)": st.column_config.NumberColumn(format="%+.1f %%"),
            "Warnung": st.column_config.TextColumn(width="large"),
        },
    )

with tab_margin:
    st.subheader("Margen-Schutz: Empfohlene neue Verkaufspreise (VK Brutto)")
    st.caption(
        f"Kalkulation: **{target_margin:.0f} %** Ziel-Marge netto + **{mp_fee:.1f} %** Marktplatzgebühr + "
        f"**{shipping_net:.2f} €** Versand netto + **{vat_pct:.0f} %** MwSt. (gerundet auf `{rounding_mode}`)."
    )
    inc_clean = result.increased[~result.increased["is_anomaly"]].copy()
    if len(inc_clean) == 0:
        st.success("Keine regulären Preiserhöhungen gefunden – deine Margen sind stabil.")
    else:
        est_units = st.number_input(
            "Geschätzte Verkäufe pro Artikel / Monat (für Gesamteffekt)",
            min_value=1,
            max_value=10000,
            value=20,
            step=5,
        )
        monthly_margin_loss = float((inc_clean["diff_eur"] * est_units).sum())
        st.warning(
            f"💸 **Ohne VK-Anpassung verlierst du ca. {monthly_margin_loss:,.2f} € Marge pro Monat** "
            f"(bei {est_units} Stück/Monat über {len(inc_clean)} verteuerte Artikel)."
        )
        mcols = ["sku", "name", "price_old", "price_new", "vk_old_rec", "vk_new_rec", "vk_diff_rec"]
        st.dataframe(
            inc_clean[mcols].rename(
                columns={
                    "sku": "Artikelnummer",
                    "name": "Artikelname",
                    "price_old": "EK Alt (€)",
                    "price_new": "EK Neu (€)",
                    "vk_old_rec": "VK Alt (Ziel) €",
                    "vk_new_rec": "Empf. VK Neu (€)",
                    "vk_diff_rec": "VK-Erhöhung (€)",
                }
            ),
            width="stretch",
            hide_index=True,
            column_config={
                "Artikelname": st.column_config.TextColumn(width="medium"),
                "EK Alt (€)": st.column_config.NumberColumn(format="%.2f €"),
                "EK Neu (€)": st.column_config.NumberColumn(format="%.2f €"),
                "VK Alt (Ziel) €": st.column_config.NumberColumn(format="%.2f €"),
                "Empf. VK Neu (€)": st.column_config.NumberColumn(format="%.2f €"),
                "VK-Erhöhung (€)": st.column_config.NumberColumn(format="%+.2f €"),
            },
        )

with tab_quality:
    st.subheader("🚨 Verdächtige Lieferanten-Fehler (Kommafehler & Ausreißer)")
    if len(result.anomalies) == 0:
        st.success("Keine extremen Preissprünge oder Kommafehler erkannt.")
    else:
        st.error(
            f"**{len(result.anomalies)} Artikel** sehen nach Lieferanten-Exportfehlern aus. "
            "Im JTL-Export-Tab kannst du diese mit einem Klick vom Import ausschließen!"
        )
        st.dataframe(
            result.anomalies[["sku", "name", "price_old", "price_new", "diff_pct", "anomaly_reason"]].rename(
                columns={
                    "sku": "Artikelnummer",
                    "name": "Artikelname",
                    "price_old": "EK Alt (€)",
                    "price_new": "EK Neu (€)",
                    "diff_pct": "Diff (%)",
                    "anomaly_reason": "Erkannter Fehler",
                }
            ),
            width="stretch",
            hide_index=True,
        )

    st.divider()
    st.subheader("🔍 EAN-Doktor (Prüfziffern & Excel-Schäden)")
    if len(result.ean_issues) == 0:
        st.success("Alle erkannten EANs sind formal gültig.")
    else:
        st.warning(
            f"**{len(result.ean_issues)} EAN-Probleme** gefunden. "
            "Abgeschnittene führende Nullen werden im JTL-Export automatisch repariert."
        )
        st.dataframe(
            result.ean_issues[["sku", "name", "ean", "ean_fixed", "ean_issue"]].rename(
                columns={
                    "sku": "Artikelnummer",
                    "name": "Artikelname",
                    "ean": "EAN Original",
                    "ean_fixed": "Auto-Reparatur",
                    "ean_issue": "Problem",
                }
            ),
            width="stretch",
            hide_index=True,
        )

with tab_email:
    st.subheader("✉️ 1-Klick Verhandlungs-E-Mail an den Lieferanten")
    st.caption("Spart Zeit im Einkauf: schickt die Top-Preistreiber + verdächtige Tippfehler sauber aufgelistet zurück.")
    ec1, ec2, ec3, ec4 = st.columns(4)
    with ec1:
        email_lang = st.selectbox("Sprache", ["de", "en"], format_func=lambda x: "Deutsch" if x == "de" else "English")
    with ec2:
        contact_name = st.text_input("Ansprechpartner (optional)", value="")
    with ec3:
        sender_name = st.text_input("Dein Name / Team", value="Ihr Einkaufsteam")
    with ec4:
        min_inc_mail = st.number_input("Ab Preiserhöhung (%)", min_value=1.0, max_value=50.0, value=5.0, step=1.0)

    subj, body = build_negotiation_email(
        result=result,
        supplier_name=supplier_name or "Lieferant",
        contact_name=contact_name,
        sender_name=sender_name,
        min_increase_pct=float(min_inc_mail),
        language=email_lang,
    )
    st.text_input("Betreff", value=subj)
    st.text_area("E-Mail-Text (kopierfertig)", value=body, height=320)

with tab_export:
    st.subheader("📦 Fertige Exporte für JTL-Ameise, Shopify, Shopware 6, Billbee & Excel")
    target_platform = st.selectbox(
        "Zielsystem für den Artikel-/Preis-Import",
        ["JTL-Ameise", "Shopify", "Shopware 6", "Billbee"],
        index=0,
    )
    ox1, ox2, ox3 = st.columns(3)
    with ox1:
        excl_anom = st.checkbox("Datenfehler / Kommafehler ausschließen", value=True)
    with ox2:
        fix_ean = st.checkbox("Führende EAN-Nullen automatisch reparieren", value=True)
    with ox3:
        only_changed = st.checkbox("Import-CSV: nur geänderte & neue Artikel", value=False)

    platform_csv, platform_fname = build_platform_export_csv(
        result,
        platform=target_platform,
        supplier_name=supplier_name,
        exclude_anomalies=excl_anom,
        use_fixed_ean=fix_ean,
        only_changed_or_new=only_changed,
    )
    vk_csv = build_jtl_vk_csv(
        result,
        exclude_anomalies=excl_anom,
        only_increased=True,
        use_fixed_ean=fix_ean,
    )
    excel_bytes = build_excel_report(result, supplier_name=supplier_name or "Lieferant")

    dc1, dc2, dc3 = st.columns(3)
    with dc1:
        st.download_button(
            f"⬇️ {target_platform}-CSV herunterladen",
            data=platform_csv,
            file_name=platform_fname,
            mime="text/csv",
            type="primary",
            width="stretch",
            on_click=_track_once,
            args=(f"dl_plat_{target_platform}", f"⬇️ Export geladen: {target_platform}-CSV"),
        )
        st.caption(f"Passendes Spalten- & Zahlenformat für {target_platform}, EAN-Text-sicher.")
    with dc2:
        st.download_button(
            "⬇️ VK-Update-CSV (nur Preiserhöhungen)",
            data=vk_csv,
            file_name=f"vk_update_{supplier_name.lower().replace(' ', '_')}.csv",
            mime="text/csv",
            width="stretch",
            on_click=_track_once,
            args=("dl_vk_csv", "⬇️ Export geladen: VK-Update-CSV"),
        )
        st.caption("Neue psychologisch gerundete Ziel-VKs für alle verteuerten Artikel.")
    with dc3:
        st.download_button(
            "⬇️ Vollständiger Excel-Report (.xlsx)",
            data=excel_bytes,
            file_name=f"preiswaechter_report_{supplier_name.lower().replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            on_click=_track_once,
            args=("dl_excel", "⬇️ Export geladen: Excel-Report"),
        )
        st.caption("Farbig formatierter Multi-Tab-Bericht für Einkauf & Geschäftsführung.")

with tab_catalog:
    c_new, c_rem, c_so = st.columns(3)
    with c_new:
        st.markdown(f"### 🆕 Neue Artikel ({len(result.new_items)})")
        st.dataframe(result.new_items[["sku", "name", "price_new", "stock_new"]], width="stretch", hide_index=True)
    with c_rem:
        st.markdown(f"### ❌ Entfallene Artikel ({len(result.removed_items)})")
        st.dataframe(result.removed_items[["sku", "name", "price_old"]], width="stretch", hide_index=True)
    with c_so:
        st.markdown(f"### ⚠️ Neu ausverkauft ({len(result.stockouts)})")
        st.dataframe(result.stockouts[["sku", "name", "stock_old", "stock_new"]], width="stretch", hide_index=True)

# --- Beta Waitlist Box (Validation Hook) ---
_render_waitlist_box("waitlist_form_diff")
