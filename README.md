# 🛡️ PreisWächter – Lieferanten-Preis- & Margen-Intelligenz

Ein 100 % Python-basiertes Web-Tool für Onlinehändler (insbesondere **JTL-Wawi**, Plentymarkets, Shopify & Shopware), um Lieferanten-Preislisten in Sekunden zu vergleichen, Margenverluste abzufangen und saubere JTL-Ameise-CSVs zu erzeugen.

## Was PreisWächter von simplen CSV-Konvertern unterscheidet
1. **Margen-Schutz & VK-Preissimulator:** Berechnet bei jeder EK-Erhöhung automatisch den neuen empfohlenen Verkaufspreis (inkl. Ziel-Marge, Marktplatzgebühren, Versand, MwSt. und psychologischer Rundung auf `.90` / `.99` / `.95`).
2. **Datenfehler- & Kommafehler-Erkennung:** Erkennt 10x/100x-Kommafehler (`14,80 → 1.480,00 €`), plötzliche `0,00 €`-Bugs und extreme Ausreißer – und schließt sie auf Wunsch automatisch vom JTL-Import aus.
3. **EAN-Doktor:** Prüft EAN-13/EAN-8-Prüfziffern, erkennt Excel-Schäden (`4.26E+12`) und repariert abgeschnittene führende Nullen automatisch.
4. **1-Klick Verhandlungs-E-Mail:** Generiert sofort eine sachliche, kopierfertige Rückfrage-E-Mail (DE/EN) an den Lieferanten mit den Top-Preistreibern und vermuteten Tippfehlern.
5. **3 fertige Exporte:** JTL-Ameise EK-CSV, JTL-Ameise VK-Update-CSV und farbig formatierter Multi-Tab-Excel-Report.
6. **Lieferanten-Profile & Beta-Waitlist:** Speichert Spalten-Mappings und Margen-Regeln lokal in SQLite.

## Lokal starten

```bash
pip install -r requirements.txt
streamlit run app.py
```

Klicke in der App einfach auf **„🚀 Demo-Listen laden“**, um alle Funktionen sofort mit realistischen Beispieldaten zu testen.

## Kostenlos online stellen (Streamlit Community Cloud)
1. Projekt in ein GitHub-Repository pushen.
2. Auf [share.streamlit.io](https://share.streamlit.io) mit GitHub anmelden.
3. Repository & `app.py` auswählen → **Deploy**.
4. Fertig – in 2 Minuten hast du eine öffentliche URL zum Testen im JTL-Forum!
