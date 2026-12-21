# Ordnerstruktur Supply Chain Management

Sortiert am 19.12.2026. Es wurden nur Dateien verschoben, nichts gelöscht. Kursdateien, die lose in `Downloads` lagen, sind mit einsortiert.

| Ordner | Inhalt |
|---|---|
| `01 Vorlesung` | Vorlesungsfolien SC_04, SC_06, SC_07 und die Chopra/Meindl-Folien (`infosand Meindl PPts.pdf`) |
| `02 Übungen und Cases/SC_04 Design – Netzwerk und Inventory` | CoolWhipes (Case-PDFs, Arbeitsdatei, Lösung), Italian Coffee Case (Lösung), NOM- und Gravity-Model-Übung; in `Original-Vorlagen` die unbearbeiteten Downloads der Übungsvorlagen |
| `02 Übungen und Cases/SC_05 Entscheidungsbaum` | Moon Micro: Aufgabe, Vorlage „Calculation DT“, Lösung |
| `02 Übungen und Cases/SC_06 Demand Planning` | Übung Lineare Regression (Vorlage) |
| `02 Übungen und Cases/SC_07 Routenplanung` | Routenplanung Savings/Sweep (Lösung) |
| `03 TFC Planspiel` | Aktuelle TFC-Dateien: `TFC-R5.xlsx`, `TFC_Purchasing_Runde5.xlsx`, `build_purchasing.py`, `forecast_archive.json`, `TFC_Wissensbasis.md` |
| `03 TFC Planspiel/Runden-Exporte` | Exporte aus dem Spiel: `TFC_-2_0/-2_1.xlsx`, `TFC_new.xlsx`, `FinanceReport*.xlsx`, `query_r3/r4.xlsx` |
| `03 TFC Planspiel/Team-Versionen` | Vom Team bearbeitete Fassungen (R4 „zupdatebetuel“, R5 Update/Final) |
| `03 TFC Planspiel/Unterlagen` | TFC-Dokumente: `inputs.pdf`, Simulationsvariablen, Levels/Extensions; `Wertstrom` mit Value-Stream-Mapping |
| `03 TFC Planspiel/Archiv` | Modelle der Runden 2–4, `Analysis_Purchasing.xlsx` und der frühere Ordner `Sicherungen` |
| `99 Sonstiges/immo` | Immobilien-Kreditvergleich (kein Supply-Chain-Thema) |
| `99 Sonstiges/Duplikate (löschbar)` | Exakte Kopien von Dateien, die bereits einsortiert sind – können gelöscht werden |

## TFC-Modell neu bauen

Aus dem Ordner `03 TFC Planspiel` heraus, mit den Exporten aus `Runden-Exporte`:

```
python build_purchasing.py "Runden-Exporte/<alt>.xlsx;Runden-Exporte/<neu>.xlsx" TFC_Purchasing_RundeN.xlsx Runden-Exporte/FinanceReport.xlsx <Team-Excel der Vorrunde>
```

`forecast_archive.json` muss im selben Ordner wie das neue Modell liegen (hier: `03 TFC Planspiel`).
