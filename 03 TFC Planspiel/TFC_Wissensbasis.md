# The Fresh Connection – Wissensbasis & Analyse Runde 0 → 1

Quelle der Zahlen: `TFC_-2_1.xlsx` (Runden −2, −1, 0, 1). Runde 0 ist eine Kopie von Runde −1 (Ausgangslage), Runde 1 ist die erste eigene Entscheidungsrunde. Hintergrundwissen aus Web-Recherche (Quellen unten).

---

## 1. Das Spiel in Kürze

- **Unternehmen:** Fruchtsafthersteller in den Niederlanden, 1 Mixer (*Fruitmix MQ*), 1 Abfüllanlage (*Swiss Fill 2*), Rohwarenlager (RM), Tank Yard, Fertigwarenlager (FG, *DC Netherlands*), Distributor *Super Service*.
- **Ziel / Score:** **ROI = Operating Profit / Investment** (Investment = Fix 2,5 Mio + Bestandswert + Maschinen + Zahlungsziele). Ausgangs-ROI der Standardversion: **−3,96 %** (Halbjahr), Vorperiode −9,94 %. Unsere Runde‑0‑Einkaufswerte (911.617 €) stimmen exakt mit diesem Standardszenario überein.
- **Rollen:** VP Sales, VP Purchasing, VP Supply Chain (SCM), VP Operations. Erfolg hängt fast nur an der **Abstimmung** zwischen den Rollen.
- **Haltbarkeit:** Fertigprodukte 20 Wochen, Konzentrate 52 Wochen, Verpackung unbegrenzt.

### Produkte & Stückliste (je Einheit, Rest = Wasser 80 %)

| Produkt | Verpackung | Orange (l) | Mango (l) | Vit C (l) | Stk/Palette |
|---|---|---|---|---|---|
| Fressie Orange 1 liter | Pack | 0,20 | – | – | 600 |
| Fressie Orange/Mango 1 liter | Pack | 0,15 | 0,05 | – | 600 |
| Fressie Orange/C-power 1 liter | Pack | 0,19 | – | 0,01 | 600 |
| Fressie Orange PET | PET | 0,06 | – | – | 1.440 |
| Fressie Orange/Mango PET | PET | 0,045 | 0,015 | – | 1.440 |
| Fressie Orange/C-power PET | PET | 0,057 | – | 0,003 | 1.440 |

Paletten Rohware: Pack 17.280 Stk, PET 1.080 Stk, Flüssigkeiten in IBC à 1.000 l (alternativ Tankwagen 30.000 l oder Fass 250 l). LKW = 30 Palettenplätze.

### Lieferanten & Kunden

| Komponente | Lieferant | Kunde | Charakter |
|---|---|---|---|
| Pack 1 liter | Mono Packaging Materials | **Food & Groceries** | Qualitäts-Supermarkt, größter Kunde, alle 6 SKUs |
| PET | Trio PET PLC | **LAND Market** | Discounter, alle 6 SKUs |
| Orange | Miami Oranges | **Dominick's** | Convenience, nur 3 PET-SKUs |
| Mango | NO8DO Mango | | |
| Vitamin C | Seitan Vitamins | | |

---

## 2. Entscheidungshebel je Rolle

**Sales** – Kundenverträge (bestimmen den **Contract Index** = Faktor auf den Standardpreis):
- Service Level (Order Lines): höher → höherer Index; Unterschreitung → hohe **Strafe**, Überschreitung → kleiner Bonus.
- Shelf Life (% der 20 Wochen, die beim Kunden noch übrig sein müssen): höher → höherer Index, aber mehr Obsoletes. Staffelung zwischen Kunden (z. B. 75 % / 70 %) lässt Ware an den „toleranteren“ Kunden abfließen.
- Order Deadline, Trade Unit (kleiner → höherer Index), Zahlungsziel, Promotion Pressure (mehr Absatz, aber Nachfragespitzen + niedrigerer Index), VMI, CO₂-Ziel.
- Shortage Rule (proportional / FCFS / Kundenpriorität), Sortiment je Kunde, Forecast.

**Purchasing** – Lieferantenwahl + Vertrag: Delivery Reliability, Delivery Window, Qualität (low/med/high → Rejects & Breakdowns), Trade Unit, Transportmodus (Schiff billig/langsam, LKW teuer/schnell), Zahlungsziel, Zertifizierung, Supplier Development.

**Supply Chain** – Safety Stock Komponenten (Wochen), Lot Size Komponenten (Wochen), Safety Stock Fertigware, Production Interval je SKU, Frozen Period.
- Faustregel Haltbarkeit: *Max. interne Lagerzeit = 20 Wo × (1 − Shelf-Life-Vereinbarung)*. Bei 75 % → 5 Wochen. **Safety Stock + ½·Produktionsintervall muss deutlich darunter liegen**, sonst Obsoletes.
- Kurzes Produktionsintervall → mehr Rüstvorgänge (Changeover, Start-up-Verlust, Mixer-Reinigung), aber weniger Bestand/Obsoletes.

**Operations** – Palettenplätze RM/FG (Überlauf = teurer Aufpreis), feste Mitarbeiter RM/FG (sonst teure Flex-Kräfte), Intake Time, Wareneingangsprüfung, Schichten, SMED, Linienspeed, Breakdown-Training, Preventive Maintenance, Linien-/Mixer-Investition (z. B. Swiss Fill 3, Multi Flex), Energiesparprojekt, Pool-Workforce.

### Kostenstruktur (Standardszenario Halbjahr, zur Orientierung)
Umsatz ~2,6 Mio · Einkauf ~0,91 Mio · Produktion ~0,49 Mio · Overhead ~0,32 Mio · Lagerkosten ~0,37 Mio (davon RM-Überlauf 42 k, Tank-Yard-Outsourcing 26 k, Verschrottung 40 k) · Handling ~0,19 Mio · Admin ~0,11 Mio · Distribution ~0,19 Mio · Strafen −168 k.

---

## 3. Was hat sich von Runde 0 auf Runde 1 verbessert?

### Gesamtbild (pro Woche)

| KPI | Runde 0 | Runde 1 | Δ |
|---|---|---|---|
| Umsatz | 88.702 € | 96.882 € | **+9,2 %** |
| Bruttomarge | 34.736 € | 46.437 € | **+33,7 %** |
| Service Level (Stück, gewichtet) | 95,4 % | 97,3 % | +1,9 pp |
| Obsoletes (Wert) | 4.421 € | 856 € | **−81 %** |
| Bestandswert Fertigware | 172.349 € | 142.993 € | −17 % |
| Bestandswert Rohware | 149.075 € | 112.672 € | −24 % |
| Einkaufswert (Runde) | 911.617 € | 873.536 € | −4,2 % |
| Transportkosten Einkauf | 189.897 € | 189.552 € | ±0 |
| Rejects (Wert) | 8.312 € | 10.399 € | **+25 %** ⚠ |
| Start-up-Produktivitätsverlust | 8.435 € | 9.907 € | +17 % ⚠ |

### Sales / Kunden
- **Food & Groceries:** Contract Index **0,81 → 0,96**, Preise +19 % (z. B. Orange 1 l 0,365 → 0,434 €), Marge/Woche 13,96 k → 23,26 k. Größter einzelner Treiber der Verbesserung.
- **Dominick's:** Index 0,98 → 1,01, Marge +13 %.
- **LAND Market:** Index 0,89 → 0,89 (unverändert), Preise gleich – **ungenutztes Potenzial**.
- Service Level (Orders) überall gestiegen (F&G 85,5 → 91,6 %, LAND 86,9 → 92,4 %, Dom. 91,2 → 94,2 %). OSA gestiegen, CO₂-Footprint pro Kunde gesunken (−7 bis −10 %).
- Absatzmengen unverändert (Nachfrage ist fix, Wachstum kam rein über Preis).

### Supply Chain
- **Obsoletes 7–9 % → 0,3–2,5 %**, FG-Reichweite 2,3–3,4 → 2,0–3,0 Wochen → Safety Stocks Fertigware gesenkt / an Shelf Life angepasst.
- **Lot Sizes Komponenten etwa halbiert:** Pack 620 k → 325 k, PET 952 k → 502 k, Orange 173 k → 116 k, Mango 15,5 k → 11,5 k. Bestellzeilen fast verdoppelt (Pack 5,7 → 10,3; PET 5,9 → 10,7). Reichweite RM 4,2–4,5 → 2,8–3,8 Wochen.
- **Production Interval Orange/C-power 1 l verkürzt** (13 → 25 Batches) → Shelf Life/Service für C-power 1 l stark besser, aber Start-up-Verlust 1.043 → 2.270 €.
- Vitamin C als einzige Komponente aufgestockt (4,2 → 6,5 Wochen) – sinnvoll wegen schwachem Lieferanten.
- Production Plan Adherence 69–83 % → 84–92 %.

### Operations
- **Swiss Fill 2:** Überstunden 9,4 → 2,1 h/Wo, Changeover 12,1 → 10,5 h, Breakdowns 10,8 → 9,3 h, Plan-Adherence 78,7 → 88,4 %. Ungenutzte Kapazität 3,9 → 8,9 h (11 %).
- **RM-Lager:** Überlauf **10,8 % → 1,5 %** (Kapazität 900 unverändert, Belegung 840 → 741). Flex-Personal leicht erhöht (0,15 → 0,31 FTE).
- **Tank Yard:** Nutzung 5,9 → 0 → keine Outsourcing-Kosten mehr.
- **FG-Lager:** Kapazität 1.500 → 1.300 Palettenplätze, Cube Utilization 70,7 → 72,7 %, Überlauf 0,13 %.
- Mixer-Reinigungszeit 14,5 → 17 % (Folge der kleineren Batches).

### Purchasing
- **Trio PET:** Liefertreue **84 % → 92 %**, Rejection 5,9 → 5,5 %, Preis +0,7 %.
- **NO8DO Mango:** Liefertreue **93,7 % → 84,0 %** ⚠, Preis leicht gesunken (−0,5 %) → vermutlich Reliability heruntergehandelt.
- **Seitan Vitamins:** Liefertreue **81,5 % → 71,7 %** ⚠ (Komponentenverfügbarkeit aber 84 → 94 % dank höherem Safety Stock).
- **Miami Oranges:** stabil 97,7 %, Preis +2,6 %, Transportkosten +13 % (mehr Lieferungen).
- **Mono Packaging:** stabil ~92,5 %, Rejection 3,6 → 3,75 %.

---

## 4. Offene Baustellen für Runde 2 (Hypothesen)

1. **LAND Market neu verhandeln** – Contract Index 0,89 liegt deutlich unter F&G/Dominick's; Service ist inzwischen besser als vereinbart (Bonus statt höherer Preis).
2. **C-power-Produkte** haben weiterhin den schlechtesten Service (89–92 %) → Vitamin-C-Lieferant (72 % Liefertreue) verbessern oder wechseln; Safety Stock VitC halten.
3. **Mango-Liefertreue** ist eingebrochen → Reliability wieder erhöhen oder Safety Stock Mango anheben, bevor Mango-SKUs leiden.
4. **Rejects steigen** (PET 5,5 %, Pack 3,75 %) → Qualität Verpackung erhöhen und/oder Wareneingangsprüfung PET/Pack; reduziert gleichzeitig Breakdowns (11,6 % Linienzeit).
5. **PET-Transportkosten** ~139 k €/Runde ≈ 47 % des PET-Einkaufswerts → Transportmodus, Trade Unit, volle LKW (Lot Size) oder näheren Lieferanten prüfen. Halbierte Lot Sizes haben Transportkosten bei Pack/Orange erhöht.
6. **Bottling:** 11 % ungenutzte Kapazität + 2,6 % Überstunden → SMED/Breakdown-Training/Preventive Maintenance statt Schichten; Changeover (13 %) ist der größte Verlust.
7. **Forecast-Fehler (MAPE 47–61 %)** unverändert hoch → mit Sales abstimmen (Forecast/Promotions), sonst braucht SCM unnötig hohe Puffer.
8. **Lagerkapazität:** RM 82 % Cube Utilization bei 900 Plätzen – nach den kleineren Lot Sizes evtl. weiter reduzierbar; FG bewusst nicht unter Bedarf schneiden (Überlauf ist teuer).

---

## 4a. Finanzreport Runde 1 (`FinanceReport.xlsx`)

ROI **+4,08 %** (R0 −7,68 %). Operating profit 159 k € (R0 −307 k), Investment 3,90 Mio. Bonus statt Strafe: +66,7 k (R0 −322,7 k). RM-Überlauf 35,4 k → 4,3 k, Tank Yard 25,3 k → 0, Scrap 40,2 k → 13,1 k, Flex-Personal Produktion 66,7 k → 15,0 k. Neu: Projekte SMED 10 k + Increase speed 15 k (Ops).
Bestätigt: Zins 7,5 % auf Bestand und Payment-terms-Saldo; 273 €/Overtime-Stunde; 10 € + 50 € je Bestellung; 100 €/Palettenplatz; 20 k € je Lieferantenvertrag. Tank Yard ≈ 6,5 k fix + 3,2 k € je Ø-Tank und Runde.

## 4b. Purchasing Runde 2 – rechnerische Plausibilisierung (Details: `TFC_Purchasing_Runde2.xlsx`)

**Abgeleitete Kostenparameter je Runde (26 Wochen):** Zins auf Bestand 7,5 %, Palettenplatz 100 €, Admin 60 € je Bestellung, Fixkosten Transport ≈ 230–250 € je Lieferung (2-Punkt-Schätzung R0/R1), variabel Pack 15,7 €/Pal., PET 27,6 €/Pal., Mango 33 €/IBC.

**Trade Unit = Wochenbedarf × Lot-Wochen ÷ Einheiten je TU**

| Komponente | Bedarf/Wo | Lot R1 | EOQ-Spanne | Vorschlag Lot | Trade Unit | Ersparnis/Runde |
|---|---|---|---|---|---|---|
| Pack 1 l | 123.755 Stk = 7,2 Pal. | 2,6 Wo (18,8 Pal.) | 3,0–3,9 Wo | 22 Pal. ≈ 3,1 Wo | Palette (Teilladung) | ~110 € |
| PET | 194.719 Stk = 180 Pal. | 2,6 Wo (465 Pal.) | 0,7–0,9 Wo | 180 Pal. = 6 LKW = 1,0 Wo | Palette, volle LKW | ~17.100 € |
| Orange | 33.291 l = 33 IBC | 3,5 Wo (116 IBC) | 1,4–1,9 Wo | 60 IBC = 2 LKW ≈ 1,8 Wo | IBC (Tank = Grenzfall) | ~3.000 € |
| Mango | 2.964 l = 3 IBC | 3,9 Wo | 3,3–4,1 Wo | 12 IBC ≈ 4 Wo | IBC | ~0 € |
| Vitamin C | 180 l | 5,3 Wo | 21–27 Wo | 3 IBC ≈ 17 Wo | IBC | ~1.000 € |

**Liefertreue/Lieferfenster: Break-even = Kosten 1 Woche Safety Stock ÷ Einkaufswert**
- PET: 1 SS-Woche = 18.834 €/Runde → Aufschlag bis **6,4 % je eingesparter Woche** gedeckt → höchste Liefertreue + kleinstes Fenster, SS 1,9 → 1,0 Wo (spart ~17.000 €).
- Pack 1,0 %, Orange 1,1 %, Mango 0,7 % je SS-Woche → dort ist Puffer billiger als Upgrade (beibehalten).
- Mango (84 %) und Vitamin C (72 %) trotzdem hochsetzen: 1 % Aufschlag = 765 € bzw. 22 €, abhängiger Umsatz = 11x bzw. 134x Einkaufswert → Versicherung gegen Service-Strafen.

**Kapitalkosten (korrigiert):** TFC verzinst Bestand UND den Zahlungsziel-Saldo mit 7,5 % je Runde (Fallstudie: 25.479 / 339.725 = 7,5 %). Weil gebundenes Kapital zusätzlich das Investment im ROI-Nenner erhöht, ist der ROI-wirksame Satz **Zins + ROI** (bei 3 % ROI: 10,5 % je Runde).

**Qualität (Tradeoff):** Upgrade kostet CI-Aufschlag × Einkaufswert. Nutzen = weniger Nachlieferungen (Rejection × Transport) + weniger Puffer + bei Verpackung weniger Breakdowns (1 h/Wo weniger Breakdown = 273 €/h Overtime × 26 = 7.098 €/Runde). PET: bei 3 % Aufschlag und Rejection 5,5 → 2 % lohnt High ab 0,4 h/Wo weniger Breakdowns (heute 9,3 h/Wo). Pack/Vitamin C schon High; Orange/Mango: Upgrade bringt < 300 € → beibehalten. Ops-Alternative: Inspection.

**Zahlungsziel (Tradeoff):** +ΔW Wochen senkt Investment um EK × ΔW/26 und spart 7,5 % Zins darauf, kostet CI-Aufschlag x. Lohnt, wenn **x < (7,5 % + ROI) × ΔW/26** → bei 3 % ROI und +4 Wochen: 1,62 %. Umgekehrt kürzeres Ziel nur gegen > 1,62 % Nachlass.

**Orange Tank vs. IBC:** Preis- (9,9 k) + Transport- (6,7 k) + Platzvorteil (9,7 k) des Tanks ≈ Tank-Yard-Kosten (26 k im Standardszenario) → Grenzfall, IBC beibehalten, bis die Tank-Yard-Kosten aus dem Report klar sind.

**Lieferantenwechsel (Supplier market, Recherche + TCO im Blatt „Lieferantenvergleich“):**
- Lieferanten-Footprint lt. Inchainge: Mono (France), Trio PET (Spain), Miami Oranges (US), NO8DO Mango (Spain), Seitan Vitamins (China, ~60 Tage Lead time).
- **Vitamin C:** Seitan ersetzen durch nahen, zertifizierten Lieferanten – ein anderes Team nahm **AIL Vitamins** (lokal). Gesamtausgabe nur ~3,8 k €/Runde, C-power-Umsatz 297 k € → selbst deutliche Preisaufschläge sind tragbar.
- **PET:** Inchainge nennt selbst „(nearby) certified supplier, FTL“ als Option. Mit Beispielannahmen (+10 % Preis, 15,7 €/Pal. Transport, 2 % Rejection) ≈ −36 k €/Runde TCO, tragbar bis ~23 % Preisaufschlag – echte Werte aus dem supplier market eintragen.
- **Mango:** NO8DO behalten; Alternative „Dalima Mango“ lieferte bei einem anderen Team schlechter.
- Nicht zertifizierte Lieferanten liefern unter Zusage: Pack 95 % vereinbart → 92,6 % geliefert; PET 96 % → 92,1 %.
- Pack (Mono, France, CI 0,994, 15 Tage) und PET (Trio, Spain, CI 0,972, 10 Tage, **Free capacity nur 3 %**) sind beide schon **Quality High** – die Rejection (3,75 % / 5,5 %) liegt also am nicht zertifizierten Lieferanten, nicht an der Qualitätsstufe. Hebel: zertifizierter Lieferant oder Inspection (Ops).
- Im Netz bekannte Alternativen (nur Teamberichte): AIL Vitamins (zertifiziert, lokal; ein Team später enttäuscht), Dalima Mango (zertifiziert; gemischte Erfahrungen), „Plantin PET“ (nur erwähnt). Den echten Lieferantenmarkt zeigt nur das Spiel.
- **Supplier market (Screenshots R2) und Bestwahl nach TCO je Runde inkl. Risiko** (Details `TFC_Purchasing_Runde2.xlsx` → Lieferantenvergleich):

| Komponente | Bestwahl | Warum | Δ TCO/Runde | Verworfen |
|---|---|---|---|---|
| Pack | **Gleichstand: Mono (Modell) oder Brit Pack (Teamwahl)** | Mit echten Sätzen (Mono 100 € + 20 €/Pal., Brit 100 € + 18 €/Pal.) kostet Brit Pack (UK, zertifiziert, 5 Tage, 20 % Kapazität, CI 1,014) nur +85 €/Runde, senkt Rejection 3,75 → ~2,25 % und Risiko 0,16 → 0,04 Wo. Modell bleibt wegen Wechselhürde bei Mono; manuelle Wahl in Lieferantenvergleich C40 | 0 bzw. +85 € | Smurfat (Poor), Swenska (4 % Kapazität), Wimberley (92 %, 2-Tage-Fenster) |
| PET | **Philyp Jones Plastics** (NL, zertifiziert, 5 Tage, 98 %, CI 1,024) → Quality auf High verhandeln | Transport (echte Sätze: Trio 150 €/Sendung + 750 €/LKW, Philyp 100 + 500) 121 k → 81 k €, Risiko 0,11 → 0,04 Wo; Middle-Qualität toleriert nur ~4 h/Wo Mehr-Breakdowns → High verhandeln | ≈ −28 k | Trio (3 % Kapazität), Plantin (15 Tage, 1-Wochen-Fenster, −6 k) |
| Orange | **Miami behalten (Teamentscheidung) + Tank statt IBC** – Calculate: CI 1,0130 → 1,0090 (−0,4 % ≈ −1,6 k Einkauf). Netto Tank ≈ +1,1 k €/Runde **nur, wenn Ops ~97 RM-Palettenplätze abbaut**, sonst ≈ −8,6 k (Tank-Yard-Kosten) | 7 Anbieter. Echte Angebote: Jugo Puro = Quality Poor (K.o.); Medina Portogal (Spanien, zertifiziert, Middle, 15 Tage, Tank, 96 %, CI 1,03) −4,7 k – mit Boat-Tank (500 statt 750 €/Tank, 30 Tage) ≈ −10 k → **Plan B**, falls Miami beim Tank keinen CI-Nachlass gibt. Miami + Tank ≈ −9,4 k (inkl. R0-Tank-Preisvorteil). Cabana (−8,4 k) nur mit angenommenen Konditionen, Risiko hoch (50 Tage, nicht zertifiziert) | 0 bzw. −9,4 k mit Tank | Aranzon (+8,2 k), Arancia (+4,3 k), Esferico (+3,1 k) |
| Mango | **NO8DO behalten**, Liefertreue 92 → 98 % verhandeln (bis +0,010 CI) | Dalima (zertifiziert, Middle, 15 Tage, 95 %, 2-Tage-Fenster) spart nur ~1,3 k €/Runde < Wechselhürde 3 k; alle Mango-Anbieter haben nur 2–4 % freie Kapazität | 0 (Dalima −1,3 k) | Mossi (Tank-only, 40 Tage, +9,4 k), Tampa (2 % Kapazität = K.o.) |
| Vitamin C | **SYI** (NL, High, 4 Tage, 98 %, IBC, 6 Wo Zahlungsziel, CI 1,0518) | ungedeckte Wochen 2,4 → 0,03; Transport 1,1 k → 0,25 k (Seitan 50 €/Drum, SYI 20 €/IBC); Mehrpreis nur ~250 €/Runde | ≈ −7,6 k | Seitan (71,7 %), YoBoMa (Poor), AIL knapp dahinter (−7,0 k, zertifiziert, Middle, 20 Tage) |

- **Supplier-Info im Spiel** zeigt die echten Transportsätze (Kosten je Sendung, je Palette/Drum/IBC, je FTL/Tank) und freie Kapazität exkl./inkl. TFC. NO8DO: 100 € je Sendung + 30 €/IBC (Truck) bzw. 20 €/IBC (Boat, 25 Tage) – bestätigt die 2-Punkt-Schätzung (111 € + 33 €/IBC).
- **Transportlogik (aus R1-Ist kalibriert):** Verpackung auf Paletten → volle LKW zum FTL-Satz; Flüssigkeiten in IBC/Drum → immer Satz je Einheit (FTL/Tank-Satz gilt nur für Tankwagen); Ist liegt ~10 % über der Formel (Kalibrierfaktor 1,10). Miami-Tank: 125 € + 1.000 € je 30.000 l = 0,0375 €/l = exakt R0-Wert.
- **Auswahlregel:** 1) zertifiziert 2) Free capacity ≥ 10 % 3) kurze Lead time/nah (Truck) 4) Quality High 5) niedrigster TCO je Runde. Wechsel, wenn Δ TCO ≤ 0 oder Risiko sinkt um ≥ 0,5 ungedeckte Wochen bei Mehrkosten < 1 % des abhängigen Umsatzes.

**Koordination (Teamentscheidung R2: RM-Plätze bleiben bei ~900):** Platzkosten sind damit fix (Parameter B35 = 0) → Lots/SS nur noch mit Kapitalkosten bewertet. Lot-Vorschläge kommen jetzt automatisch aus Blatt **„Sensitivität Lager“** (geplante Kapazität = Parameter B36 = 900): Strategie λ = 10 €/Platz → Pack 30 Pal. (1 LKW ≈ 4,2 Wo), PET 360 Pal. (12 LKW ≈ 2,0 Wo), Orange 88 IBC (≈ 2,6 Wo), Mango 14 IBC (≈ 4,7 Wo), Vitamin C 4 IBC; SS Pack 1,5 / PET 1,5 / Orange 2 / Mango 2 / Vit C 2 Wo. Bedarf 870 Plätze, Ø-Auslastung 67 %, Summe der Spitzen 94 % → kein Überlauf (R1 noch 4,3 k). Lot/SS bringen ~1,9 k €/Runde; der große Hebel sind die Lieferantenwechsel (≈ −39 k).

**Sensitivität Palettenplätze (Gesamtkosten Platz + Bestellung + Kapital je Runde, ggü. 900):** 500 = passt nicht · 600 = −20,6 k (★ kostenoptimal, kleine Lots: PET 120 Pal., Orange 43 IBC) · 700 = −16,1 k · 800 = −8,9 k · 900 = 0 · 1.000 = +9,5 k · 1.100 = +19,5 k. → Jede Kapazitätsänderung nur zusammen mit den Lots aus der jeweiligen Zeile. Regel nach Ist-Auslastung: Overflow > 2 % → aufstocken; Auslastung < 70 % → abbaubar; Orange-Tank lohnt erst, wenn ≥ 94 der ~104 frei werdenden Plätze abgebaut werden. **Orange-Tank lohnt ohne Platzabbau nicht (−9,4 k) → IBC behalten, Tank-Deal NICHT klicken.**

---

## 4-FINAL. Finale Purchasing-Eingaben Runde 2 (Stand: alle Tests abgeschlossen)

| Komponente | Lieferant | Quality | Liefertreue | Fenster | Zahlungsziel | Trade unit | CI final | Netto Deal €/Runde |
|---|---|---|---|---|---|---|---|---|
| Pack | Mono (bleibt) | High | 95 % | 4 hours | 8 Wo | Pallet | 1,0008 | +1.109 |
| PET | **Philyp Jones** (neu, Trio kündigen) | **High** | 96 % | 1 day | 8 Wo | Pallet | 1,0298 | +12.116 |
| Orange | Miami (bleibt) | High | 99 % | 4 hours | 8 Wo | IBC (kein Tank) | 1,0191 | +5.712 |
| Mango | NO8DO (bleibt) | High | **86 %** | 4 hours | 8 Wo | IBC | 1,0151 | +3.886 |
| Vitamin C | **SYI** (neu, Seitan kündigen) | High | 98 % | 4 hours | 8 Wo | IBC | 1,0558 | +13 |

Summe Deals netto ≈ +22,8 k €/Runde · Lieferantenwechsel (TCO) ≈ −39 k €/Runde · Einkauf +17,4 k, Transport −44,6 k, Zins −9,6 k → Operating profit ≈ +37,4 k, Investment 3,76 Mio → **ROI aus Purchasing ≈ 5,2 % (R1 4,08 %)**. Lieferantenkredit +128 k €, keine Vorauszahlung. Lots/SS an SCM: Pack 30 Pal. / PET 360 Pal. (12 LKW) / Orange 88 IBC / Mango 14 IBC / Vit C 4 IBC; SS 1,5 / 1,5 / 2 / 2 / 2 Wo. RM-Plätze 900 halten (Ø 602, Spitze 850).

**ROI-Hebel Purchasing R2 (Onepager, Blatt Start):**

| Hebel | Δ Operating profit €/Runde | Δ Investment € | Δ ROI |
|---|---|---|---|
| Transport (PET aus NL, Vitamin C aus NL, volle LKW) | +44.611 | 0 | +1,14 Pkt |
| Einkaufspreis / CI (zertifizierte, nahe Lieferanten + Deal-Aufschläge) | −17.358 | 0 | −0,45 Pkt |
| Zahlungsziele 8 Wo (Lieferantenkredit 61,7 k → 189,5 k) | +9.587 | −127.830 | +0,38 Pkt |
| Bestand (Lots/SS) | +580 | −7.729 | +0,02 Pkt |
| Summe (inkl. Nichtlinearität) | +37.420 | −135.559 | +1,14 Pkt → ROI 5,22 % |

Je Komponente: PET +30,1 k (größter Hebel), Orange +2,2 k, Mango +3,4 k, Vitamin C +0,7 k, Pack +0,5 k.

**Klarstellungen (Team, 30.10.):**
- **Free capacity ist keine Eingabe:** Sie ist eine Eigenschaft des Lieferanten, genau wie Lead time, Certification und Country. In Empfehlung R2 sind diese Zeilen grau und gelten als nicht einstellbar. Free capacity wirkt nur über die Lieferantenwahl: unter 10 % zieht das Modell 4 Pkt Liefertreue ab, unter 3 % ist der Lieferant K.o.
- **Mono bestätigt:** Mono hat den günstigsten CI unter den Pack-Anbietern mit mindestens 10 % Free capacity (0,994 gegenüber Brit Pack 1,014) und liefert seit R0 stabil.
  - Bei den harten Kosten (Einkauf + Transport + Zahlungsziel) ist Mono 1,6 k €/Runde günstiger.
  - Brit Pack hatte nur bei den modellierten Risiko- und Rejection-Kosten einen Vorteil.
  - Im Ranking inklusive Deal liegt Mono 972 €/Runde vorn.
- **Wechselhürde und Ranking:** Die Wechselhürde (Parameter B33) hat das Team auf 0 gesetzt. Das Ranking im Lieferantenvergleich zieht stattdessen die verhandelten Deals ab (neue Zeile „Verhandelte Deals netto“). Neue Zellen für die manuelle Wahl: Pack C41, Orange C201.
- **Orange:** Cabana liegt im Modell 3,6 k vorn, aber nur mit angenommenen Konditionen (nicht zertifiziert, 50 Tage). Miami bleibt Teamentscheidung.

**Umbau zum integrierten Teammodell (30.10., Stand nach SCM-Screenshot):**
- **Aufbau:** 11 Tabs.
  - Start (Onepager), Eingaben (ein Blatt für alle Bereiche, Abschnitte farbig je Bereich).
  - Purchasing (grün): Empfehlung R2, Negotiate, Lieferantenvergleich.
  - Schnittstellen (orange): Implikationen, Lot & Trade Unit (enthält jetzt den Break-even-Block), Sensitivität Lager.
  - Finance (blau): P&L Forecast.
  - Basis (grau): Audit & Annahmen, Daten.
  - Parameter wurde in Eingaben übernommen (Abschnitt „Modellannahmen“ ab Zeile 44). Koordination steckt jetzt in Implikationen, Liquidität & ROI im P&L Forecast.
- **SCM-Eingaben steuern das Modell:** Safety stock und Lot size (weeks) je Komponente stehen in Eingaben, Zeilen 14/15. Lot (TU) = Wochen × Wochenbedarf, aufgerundet. Der Purchasing-Vorschlag steht in den Zeilen 16/17, die Abstimmung in Zeile 18.
- **Transport steckt im Einkaufspreis:** Der FinanceReport hat keine eigene Transportzeile. Purchase value = Menge × Preis. Bei Pack ist der Materialpreis in R0 und R1 identisch (0,02982 €), der Preisunterschied ist genau der Transport je Stück.
  - Modell jetzt: Materialpreis = Preis − Transport/Menge (Daten W). Der CI wirkt nur auf den Materialpreis.
  - Die frühere ROI-Brücke hat den CI-Aufschlag auch auf den Transportanteil gerechnet.
- **P&L Forecast R2 mit den aktuellen SCM-Eingaben** (SS 1,5/2/2/1,5/6, Lot 2/2/3/3/4 Wo):
  - Operating profit ≈ 224 k, ROI ≈ 5,9 % (40 Punkte).
  - RM-Spitze 929 > 900 Plätze, deshalb Overflow ≈ +5,7 k.
- **Mit dem Purchasing-Vorschlag** (SS 1,5/1,5/2/2/2, Lot 4,2/2,0/2,6/4,7/22 Wo):
  - Operating profit ≈ 232 k, ROI ≈ 6,1 %. Die RM-Spitze von 851 Plätzen passt.
  - Annahme: Die Projektkosten aus R1 (25 k) fallen nicht erneut an.
- **Teamentscheidung 30.10.: SCM übernimmt den Purchasing-Vorschlag.**
  - Safety stock: 1,5 / 1,5 / 2,0 / 2,0 / 2,0 Wochen.
  - Lot size: 4,1 / 1,9 / 2,6 / 4,7 / 22,2 Wochen (Pack, PET, Orange, Mango, Vitamin C). Der Vorschlag wird auf 0,1 Wochen abgerundet, damit das Lot volle LKW bzw. IBC bleibt: Pack 30 Paletten = 1 LKW, PET 343 Paletten, Orange 87 IBC, Mango 14 IBC, Vitamin C 4 IBC.
  - Forecast R2: Operating profit ≈ 235,2 k, Investment ≈ 3,78 Mio, **ROI ≈ 6,2 % (40 Punkte)**.
  - Lager: RM-Spitze 832 von 900 Plätzen, kein Overflow. Audit alle Checks ✓.
  - Für 7,5 % fehlen ≈ 48 k Operating profit, die von Operations und Sales kommen müssen.
- **Bereichs-Tabs mit einheitlicher Logik (30.10.):** Purchasing, Supply Chain, Operations, Sales und Finance haben je einen Tab mit denselben Spalten: Ist | Empfehlung | Eingabe (überschreibt, gelb) | Im Modell | Status | Begründung.
  - Das ganze Modell rechnet nur mit „Im Modell“: Lots, Lager, Transport, Implikationen, P&L Forecast und Onepager.
  - Getestet: Lot Pack 4,1 → 2,0 Wo ergibt 15 Paletten und doppelt so viele Lieferungen. Mono mit 4 Wo und CI 0,9940 ergibt weniger Lieferantenkredit und mehr Zinsen. Zusammen sinkt der ROI von 6,23 % auf 6,16 %, der Status zeigt „⚠ überschrieben“.
  - Die Modellannahmen liegen jetzt in „Audit & Annahmen“ (Teil C ab Zeile 44). Empfehlung R2, Negotiate und Lieferantenvergleich sind hellgrün (Purchasing-Analyse).
- **Zahlungsziel-Trade-off (gemessen, je Runde):**

  | Lieferant | CI-Kosten +4 Wo | Zinsersparnis | Netto (nur Zins) | Netto inkl. ROI-Effekt |
  |---|---|---|---|---|
  | Philyp | 1.030 € | 2.858 € | +1.828 € | +4.200 € |
  | Mono | 656 € | 1.161 € | +505 € | +1.468 € |
  | Miami | 2.112 € (inkl. +1 Pkt Liefertreue) | 4.526 € | +2.414 € | +6.172 € |
  | NO8DO | 368 € | 881 € | +513 € | +1.244 € |
  | SYI | +2 Wo | – | ≈ 0 € | – |
  | **Summe** | | | **+5,3 k** | **+13,1 k** |

  - Gemessen kostet die Verlängerung 0,13–0,19 % CI je Woche. Die Grenze liegt bei 0,46–0,71 % je Woche (Zins + ROI, bezogen auf die Rechnung inkl. Transport).
  - Ein kürzeres Zahlungsziel lohnt also nur, wenn der Lieferant mehr als ~0,5 % CI je Woche nachlässt, also das 3- bis 4-Fache dessen, was die Verlängerung gekostet hat.
  - Miami mit 4 Wo und „When ordering“ bei 30 Tagen Lead time hieße 0,3 Wochen Vorauszahlung.
- **Tab-Gruppen je Bereich (30.10., 17 Tabs):** Kräftige Farbe = Entscheidung, helle Farbe = Rechnung.
  - Purchasing: Empfehlung R2, Negotiate, Lieferantenvergleich.
  - Supply Chain: SCM Rechnung (früher Implikationen, jede Spalte mit Formel im Kopf), Lot & Trade Unit.
  - Operations: Ops Rechnung (RM-Bedarf, Wareneingang, Kapazitäts-Szenarien, Ops-Zeilen im P&L), Sensitivität Lager.
  - Sales: Sales Rechnung (Rest-Haltbarkeit, Kunden R1, Komponentenrisiko je Produktgruppe, Sales-Zeilen im P&L).
  - Finance: P&L Forecast.
  - Basis: Audit & Annahmen, Daten.
  - In allen Bereichs-Tabs ist die EMPFEHLUNG fett und grün, der Spielwert blau.
- **Start neu:** oben Ablauf und Farben; darunter die ROI-Grafik Ist/Forecast/Plan R0–R6; dann eine Tabelle je Entscheidung mit Spielwert, Empfehlung, Rechnung, Wirkung und Status.
- **ROI-Plan (Finance-Tab, überschreibbar):** R2 7,5 %, R3 7,5 %, R4–R6 11 %. Ist: R0 −7,68 %, R1 4,08 %. Forecast R2: 6,2 %.
- **Herleitung der Lots (SCM Rechnung, ab Zeile 24):** Wochenbedarf (TU) → ① EOQ ohne Platzgrenze → ② Lot mit Platzgrenze (Schattenpreis λ = 10 €/Platz, Bedarf 870 statt 1.140 Plätze ohne Grenze) → ③ Wochen auf 0,1 abgerundet (Paletten in vollen LKW à 30, Säfte in ganzen IBC). Daraus folgen Lot (TU), LKW, Lieferungen, Bestell- und Kapitalkosten, Plätze Ø/Spitze. EOQ in TU: Pack 41 / PET 645 / Orange 100 / Mango 15 / Vitamin C 7,7 (auf 26 Wochen begrenzt → 4 IBC).
- **SCM Rechnung neu aufgebaut (30.10.):** Logische Kette von links nach rechts mit Einheit in jedem Kopf. Jede Spalte rechnet direkt im Blatt; der Rechenkern dient nur noch zur Kontrolle (Spalte Y).
  - E: Inhalt je TU (Umrechnungstabelle Zeile 13–20: Drum 250 l, IBC 1.000 l, Tankwagen 30.000 l, 30 Paletten je FTL, 17.280 Packs bzw. 1.080 PET je Palette).
  - G = F ÷ E (Wochenbedarf in TU), I = ⌈H × G⌉ (Lot in TU), J = I × E, K = 26 × F ÷ J (Lieferungen), M = I ÷ 30 (LKW), O = N × G (SS), P/Q = Ø/Spitze (Plätze).
  - Die Herleitung der Lots ab Zeile 33 zeigt die EOQ-Rechnung offen: √(2 × Bedarf/Runde × Kosten je Lieferung ÷ Kapitalkosten je Einheit) ÷ Inhalt je TU.
- **LKW-Abrechnung (an R1-Ist geprüft, 31.10.):** Volle LKW zahlen den FTL-Satz, Restpaletten den Palettensatz (höchstens 1 FTL). Damit liegt der Faktor Ist ÷ Formel bei PET bei 1,10 und bei Pack bei 1,09, also wie bei allen anderen Komponenten (1,10). Die alte Annahme „angebrochener LKW = ganzer LKW“ ergab für PET 1,076.
- **Warum die Lots kostenoptimal sind (SCM Rechnung, Lot-Optionen ab Zeile 46):** Je Komponente sind ±0,3 Wochen um das Lot mit Platzgrenze durchgerechnet: Transport mit echter LKW-Abrechnung + 60 € Verwaltung je Lieferung + Kapitalkosten (Lot ÷ 2 × Wert × 11,6 %). Zulässig ist eine Option, wenn der RM-Bedarf ≤ RM-Plätze und das Lot ≤ 26 Wochen ist. Die günstigste zulässige Option ist die Empfehlung.
  - Ergebnis: Pack 4,1 Wo (30 Pal. = 1 LKW), PET 2,0 Wo (361 Pal., 12 LKW; 2,2 Wo wäre über der Platzgrenze), Orange 2,4 Wo (80 IBC), Mango 4,8 Wo (15 IBC), Vitamin C 21,9 Wo (4 IBC; 5 IBC wären > 26 Wo).
  - Die Kostenkurve ist flach: Benachbarte Optionen kosten 10–770 €/Runde mehr.
  - Forecast mit diesen Lots: ROI 6,34 %.
- **Kein Zirkelbezug:** Der Lieferantenvergleich (Transport, Trade-Unit-Kosten), Negotiate und der Tank-Break-even bewerten beim Lot mit Platzgrenze, also für alle Lieferanten gleich. Der Transport beim gewählten Lot steht in SCM Rechnung Z/AA und geht ins P&L.
- **Weitere Spiel-Variablen (Präsentation „The 6 Rounds“) in den Bereichs-Tabs, Status „⚠ offen“ bis eingetragen:**
  - Operations: Schichten, FTE Wareneingang/-ausgang, SMED, Increase speed, Intake time, Preventive maintenance, Breakdown-Training, Raw materials inspection.
  - Supply Chain: Frozen period, Safety stock Fertigware, Production interval.
  - Sales: Service level, Order deadline, Shortage rule, Kunden-Zahlungsziel. Das Kunden-Zahlungsziel rechnet im P&L mit (Forderungen und Zins).
  - KPI-Auswahl (Extension d) je Bereich.
- **Fertigwarenlager (Ops Rechnung, Teil E):** Ist R1: 1.300 Plätze, Ø 945 belegt (73 %), Overflow 0,13 % = 1,2 Paletten = 471 € → 383 € je Overflow-Palette und Runde.
  - Annahme: Der Bestand pendelt gleichmäßig um den Durchschnitt. Kalibriert auf den Ist-Overflow ergibt das h = 399, also Spitze ≈ 1.344 und Tiefstand ≈ 546 Paletten.
  - Platzkosten + erwarteter Overflow: 1.100 → 124,3 k · **1.150 → 124,1 k (optimal)** · 1.200 → 125,0 k · 1.300 → 130,5 k. 1.150 statt 1.300 spart ≈ 6,4 k €/Runde.
  - Gilt nur, solange SCM Sicherheitsbestand und Produktionsintervall der Fertigware nicht stark ändert. Mit dem Export R2 prüfen.
  - Forecast mit 1.150 FG-Plätzen: ROI 6,50 %.
- **Sicherungen:** Vor jedem Ersetzen der Excel liegt eine Kopie im Ordner `Sicherungen/`.
- **Notenstufen (Präsentation):** < 0 % = 10, 0–5 % = 30, 5–7,5 % = 40, 7,5–11 % = 50, ≥ 11 % = 60 Punkte. ≥ 11 % ist erst ab Runde 4 realistisch, wenn Promotions die Nachfrage ändern können.

## 4c. CI-Optimierung im Negotiate (Blatt „Negotiate“)

Verhandelbare Hebel (Dropdowns/Felder im Spiel): Quality, Payment term, Trade unit, Agreed delivery reliability, Delivery window (bei manchen Lieferanten Transport mode). Jeder Hebel wird in beide Richtungen getestet; Grenze = Nutzen ÷ Einkauf × Basis-CI.

| Hebel | Nutzen-/Kostenlogik | Betrifft |
|---|---|---|
| Quality | Rejection × Faktor (High 1 / Middle 1,5 / Poor 2,5) × Transport + bei Verpackung 1 h/Wo Breakdowns je Stufe × 273 €/h × 26 | Operations |
| Liefertreue | Lead time/7 × Δ × (Kosten 1 SS-Woche + Wochenumsatz × Risikofaktor) | SCM, Sales |
| Lieferfenster | ½ × Δ Tage/7 × Kosten 1 SS-Woche | SCM, Operations |
| Zahlungsziel | (7,5 % Zins + ROI) × ΔWochen/26 × Einkauf | Finance |
| Trade unit / Mode | Transport (Supplier-Info) + Lager/Tank-Yard | Operations, SCM |

**Leitplanken** (werden nie empfohlen, egal wie billig): Qualität nicht senken · vereinbarte Liefertreue ≥ 95 % · Lieferfenster ≤ 1 day · Tank nur innerhalb Haltbarkeit/mit Platzabbau.
Wichtigste Grenzen: Philyp Quality Middle → High bis +0,030 CI; Zahlungsziel +4 Wo bis +0,018 (alle); Mango 92 → 98 % bis +0,010; Miami Tank (CI 1,0090) → abgelehnt bei festen RM-Plätzen. Deals wandern automatisch in die Empfehlungsmatrix (Paket-CI inklusive) und in die Gesamtwirkung (Koordination).

### Gerechnete Pakete (Team, Calculate)

| Lieferant | Paket | CI Basis → Paket | Grenze | Netto €/Runde (Modell) |
|---|---|---|---|---|
| Philyp Jones | Quality High + Fenster 4 hours + Zahlungsziel 8 Wo | 1,0240 → 1,0318 | +0,0483 | +11.616 |
| Miami Oranges | Liefertreue 99 % + Zahlungsziel 8 Wo | 1,0130 → 1,0191 | +0,0209 | +5.712 |
| Mono | Liefertreue 98 % + Zahlungsziel 8 Wo | 0,9940 → 1,0068 | +0,0264 | +1.383 |
| NO8DO Mango | Liefertreue 98 % + Zahlungsziel 8 Wo | 1,0500 → 1,0641 | +0,0284 | +1.038 |
| SYI | Liefertreue 99 % + Zahlungsziel 8 Wo | 1,0518 → 1,0568 | +0,0163 | +27 |
| **Summe** | alle „Paket-Deal ✓“ | | | **+19.776** |

**Zahlungsziel-Check:** Selbst wenn der gesamte Paket-Aufschlag vom Zahlungsziel käme, liegt er unter dessen Grenze (Philyp 0,0078 < 0,0182 · Mono 0,0128 < 0,0177 · Miami 0,0061 < 0,0180 · NO8DO 0,0141 < 0,0187 · SYI 0,0050 < 0,0094) → 8 Wochen sind über ROI (Zins 7,5 % + ROI-Nenner) gerechtfertigt, nicht nur über Liquidität. Offen ist eher die Liefertreue bei Mono (Grenze 0,0087) und NO8DO (0,0097): Einzeltest „nur Zahlungsziel 8“ klärt, was die Liefertreue kostet.
**Einzeltests „nur Zahlungsziel 8“ (Team):** Mono (95 %): 0,9940 → 1,0008 (Δ +0,0068, Grenze 0,0177 → netto ≈ +1,1 k €/Runde); NO8DO: 1,0500 → 1,0551 (Δ +0,0051, Grenze 0,0187 → netto ≈ +1,0 k €/Runde). Rest des Pakets = Liefertreue: Mono 1,0068 − 1,0008 = +0,0060 (Grenze 0,0087 ✓, Polster ≈ 270 €), NO8DO ≈ +0,009 (Grenze 0,0097 ✓, praktisch Break-even – strategisch wegen Mango-Risiko gerechtfertigt). Messpunkte Mono: (95 %, 4 Wo) 0,9940 · (95 %, 8 Wo) 1,0008 · (98 %, 8 Wo) 1,0068.
**Teamwissen Liefertreue:** Die tatsächliche Liefertreue lässt sich per Vertrag kaum ändern – Zusage = Ist + 1–2 Pkt reicht (Parameter B37/B38). Modell bewertet Liefertreue-Hebel nur noch bis Ist + 2 Pkt, Senkungen erst ab Ist + 1 Pkt gesperrt. Folgen: Mono bleibt 95 % (98 % war wirkungslos, ≈ +0,006 CI) → Paket = nur Zahlungsziel 8 (CI 1,0008); NO8DO 98 % wirkungslos (Ist 84 %) → Paket = nur Zahlungsziel 8 (1,0551), Lean-Test 86 %; SYI 99 % wirkungslos; Miami 99 % noch im wirksamen Bereich (Ist 97,7 %).
**Zahlungsziel bleibt 8 Wochen:** Mono kostet +0,0068 CI ≈ 690 €/Runde, bringt Zins 7,5 % × 15,5 k = 1.170 € + ROI-Nenner ≈ 630 € → netto +1,1 k; NO8DO 370 € Kosten vs. ≈ 1,36 k Nutzen. Prüfen im R2-Report: Investment „Payment terms“ sollte um ~125 k sinken, Interest entsprechend.
**Spar-Tests (Team):** NO8DO 86 % / 4 Wo → **1,0100** (−0,0400 = −2,9 k €/Runde, tatsächliche Liefertreue bleibt ~84 %) → neues bestes Paket. Mono 94 % / 4 Wo → 0,9930 (nur −0,0010, wiegt das kleine Risiko nicht auf → 95 % bleiben). Philyp High / 96 % / 1 day / 4 Wo → 1,0230 (netto 8,8 k < 11,6 k des Pakets mit 8 Wo). Alle Messungen stehen im **Testprotokoll** (Blatt Negotiate) mit Netto-Wert und ★ für das beste gemessene Paket je Lieferant. Offene Kombi-Tests: NO8DO 86 % + 8 Wo, Philyp High + 96 % + 1 day + 8 Wo, SYI 98 % + 8 Wo.
**Lieferfenster:** wirkt im Modell nur über Puffer; bei festen RM-Plätzen klein (Philyp 1 day → 4 hours ≈ 74 €/Runde). Eher Lean-Hebel: Fenster auf 1 day lockern, wenn der CI sinkt (Leitplanke ≤ 1 day; Implikation: Wareneingang muss flexibler planen).

### Liquidität & ROI (Blatt „Liquidität & ROI“)
- Effektives Zahlungsziel = Wochen − Lead time, wenn „When ordering“. R1: Miami zahlte faktisch **vor** Lieferung (4 Wo − 30 Tage = −0,3 Wo), Seitan ebenso (8 Wo − 60 Tage).
- R2-Plan: Lieferantenkredit 61,7 k → 190,7 k € (+129 k), kein Lieferant mit Vorauszahlung → Liquidität geschützt. Working Capital −137 k €.
- ROI-Brücke (nur P&L/Investment, ohne Service-/Risikoeffekte): Einkauf +22,1 k, Transport −44,6 k, Zins Zahlungsziel −9,7 k, Zins Bestand −0,6 k → Operating profit +32,8 k; Investment 3,90 → 3,76 Mio → **ROI 4,08 % → ~5,10 %** (nur Purchasing).

### Aufbau Masterfile (`TFC_Purchasing_Runde2.xlsx`)
Start → Empfehlung R2 (Eingaben) → Implikationen (Übergabe Ops/SCM/Sales/Finance: RM-Plätze Ø 602 / Spitze 850 von 900, 224 Paletten/Wo, 1,4 Lieferungen/Wo, Meldebestände, Lead times, Rejection-Erwartung PET 3,3 %) → Negotiate → Lieferantenvergleich → Liquidität & ROI → Koordination / Sensitivität Lager → Audit & Annahmen (10 automatische Checks, Annahmen-Register) → Rechenkern (Lot & Trade Unit, Break-even, Parameter mit Spalte Typ, Daten).

## 4d. Runde 2: Forecast vs. Ist und Umstellung auf Runde 3 (12.11.2026)

Quelle: `TFC_new.xlsx` (Export R1–R2), `FinanceReport_new.xlsx`, Forecast = `TFC_Purchasing_Runde2.xlsx` (Teamstand 30.10.). Neues Modell: `TFC_Purchasing_Runde3.xlsx`, Tab **Forecast vs Ist**. Der Forecast wird in `forecast_archive.json` archiviert.

**ROI R2: Forecast 6,23 % → Ist 7,63 % (50 Punkte statt 40).**

| Position | Forecast | Ist | Δ | Ursache |
|---|---|---|---|---|
| Umsatz | 2.452 k | 2.570 k | +117,6 k | Sales: höhere Verkaufspreise (neue Kundenverträge), nicht eingetragen |
| Bonus/Penalties | 66,7 k | 33,4 k | −33,3 k | Folge der neuen Kundenverträge |
| Einkauf inkl. Transport | 831,8 k | 836,9 k | +5,1 k (+0,6 %) | Purchasing-Modell trifft |
| Handling | 123,8 k | 143,9 k | +20,1 k | Raw materials inspection: Wareneingang 63,8 → 77,7 h/Wo |
| Projektkosten | 0 | 14 k | +14 k | SMED 10 k erneut + Training 4 k: Projekte kosten je Runde |
| Overflow RM | 4,3 k | 14,0 k | +9,6 k | Im Spiel liefen größere Lots/SS (PET-Bestand 3,3 statt 2,5 Wo) |
| Verschrottung | 13,1 k | 19,5 k | +6,4 k | Obsoletes gestiegen (Ursache offen, Sales) |
| FG-Plätze | 130 k | 120 k | −10 k | Team wählte 1.200 Plätze |
| Investment Payment terms | 228 k | 56,6 k | −171,5 k | Mehr, als die Lieferanten erklären: vermutlich kürzeres Kunden-Zahlungsziel (Sales bestätigen) |

**Treiber:**
- Transportformel bestätigt: Supplier-Info × 1,10 trifft alle 5 Lieferanten (±1 %).
- Liefertreue geliefert: Mono 92,7 %, Philyp 93,9 % (zertifiziert, trotzdem 2,1 Pkt Lücke), Miami 98,0 %, NO8DO **72,6 %** (R1 84 %), SYI 100 %.
- PET-Rejection mit Philyp (High) 2,8 % (Trio R1 5,5 %). Breakdowns 9,3 → 3,1 h/Wo.
- Im Spiel liefen andere SCM-Werte als geplant, aus dem Export abgeleitet:
  - Lot: Pack 4,8 / PET 2,4 / Orange 3,1 / Mango 5,7 / Vitamin C 28 Wo.
  - SS: 1,5 / 2,1 / 2,1 / 1,2 / 6,1 Wo, also praktisch die R1-Werte.

**Kalibrierung für R3 (im Modell umgesetzt):**
- Liefertreue-Zusage nie senken (B38 = 0). Eine Erhöhung wirkt zu ≈ 50 % (B37).
- Die Lücke zwischen vereinbart und geliefert gilt jetzt für alle Kandidaten (B17 = 2,2 Pkt).
- Free-capacity-Abschlag 4 → 8 Pkt.
- Transport-Fixkosten aus der Supplier-Info, die variablen Kosten aus dem Ist je Lieferung.
- Projekte kosten je Runde. Overflow RM wird als Sägezahn berechnet. FG-Lager mit R2-Daten neu kalibriert.

**Gegenprobe der Empfehlungen (12.11., nach Rückfrage Team):**
- **Lager:** Zusätzlich zum Sägezahn rechnet jetzt eine Normalverteilung mit. Ihre Streuung ist so kalibriert, dass der Ist-Overflow herauskommt.
  - FG: σ/Ø 0,18 (R1) bzw. 0,20 (R2), also stabil.
  - RM: σ/Ø 0,20 bzw. 0,28.
- **Fertigwarenlager:** Optimum laut Gleichverteilung 1.100 Plätze, laut Normalverteilung 1.000. 1.200 war also zu groß.
  - Empfehlung = der größere der beiden Werte, höchstens 100 Plätze Abbau je Runde, also **1.100**.
  - Ersparnis 3,4 k (Gleichverteilung) bzw. 6,7 k (Normalverteilung). Im P&L steht der vorsichtige Wert mit 8,2 k Overflow.
- **Overflow Rohwarenlager:** Der Sägezahn mit der Summe der Spitzen unterschätzte den Ist-Overflow deutlich (R1 0,4 k statt 4,3 k).
  - Neu im Modell: Normalverteilung mit Ø × 1,05 (das Modell lag R1/R2 3–7 % unter Ist) und σ/Ø 0,24.
  - Forecast mit Plan-Lots/SS: ≈ 0,9 k statt 0. Bleibt der Stand von R2, sind es wieder ≈ 7–14 k.
- **RM-Plätze:** Laut Normalverteilung wären ≈ 750–800 Plätze billiger. Inkrementell aber erst senken, wenn R3 den niedrigeren Bestand bestätigt.
- **Vitamin-C-Safety-stock:** bleibt bei 6 Wochen. Der gesamte Bestand ist nur ≈ 0,7 k € wert, eine Senkung brächte weniger als 0,1 k €/Runde.
- **Startblatt:** neue Brücke „R2 gespielt → R3 Wert fürs Spiel“ mit Δ Operating profit, Δ Investment und Δ ROI je Hebel.
  - Lots + Safety stock: +16,9 k
  - FG-Plätze: +3,4 k
  - Summe: +20,3 k, ROI 7,63 → **8,23 %**

**Spiel-Hinweise R2 umgesetzt (13.11.):**
- **„FG relativ leer“:** Die Empfehlung ist jetzt die robuste Wahl über beide Lagermodelle (kleinste maximale Mehrkosten): **1.050 Plätze**.
  - Mehrkosten höchstens 0,3 k über dem Optimum des jeweiligen Modells.
  - P&L-Overflow = Mittel beider Modelle (10,7 k).
- **„Hohe Komponentenverfügbarkeit“:** Safety stock nach der Verfügbarkeit R1/R2.
  - PET 2,1 → 1,5 und Vitamin C 6,1 → 1,0 Wo (beide 100 % verfügbar).
  - Pack 1,5 und Orange 2,0 halten (nur ≈ 99 %).
  - Mango 1,2 → 2,5 Wo (98,2 %, als einzige Komponente unter 99 %).
- **„Vitamin C hoher Bestand“ (20 Wo):** Neuer Parameter B42 „max. Lot-Reichweite 12 Wo“.
  - Vitamin-C-Lot 2 IBC (10,9 Wo) statt 4–5 IBC. Ø-Bestand ≈ 6,5 statt 20 Wo, kostet ≈ 0,2 k €/Runde.
- **„NO8DO deutlich unter Zusage“:** Geliefert R−2…R2: 93,8 / 93,7 / 93,7 / 84,0 / 72,6 %.
  - Dalima: zertifiziert, aber ebenfalls 4 % Free capacity, 15 Tage Lead time und Transport +1,9 k. Damit sinken die ungedeckten Wochen nur von 0,39 auf 0,33.
  - Ein Wechsel kostet ≈ +2,9 k €/Runde, auch bei Risikofaktor 65 %.
  - Dalima als Negotiate-Block ergänzt: Das Paket High · 8 Wo · 1 day müsste CI ≈ 0,99 erreichen, um NO8DO zu schlagen.
  - Empfehlung: NO8DO + Mango-SS 2,5. Zwei Calculate-Tests im Spiel (NO8DO 92 %/8 Wo, Dalima-Paket).
- **Forecast R3 danach:** ROI **8,29 %**.
- **Teamentscheidung Mango (13.11.): Wechsel NO8DO → Dalima.**
  - Begründung: Es gibt keine Wechselkosten. Schlechte Lieferanten bleiben schlecht (NO8DO fallend: 93,7 → 84,0 → 72,6 %).
  - Paket: High · 95 % · 1 day · 8 Wo.
  - CI geschätzt 1,033 (Angebot 1,0205 + High + 1 day + 8 Wo). Im Spiel „Calculate“ und `DALIMA_CI` im Skript eintragen.
  - Laufende Mehrkosten ≈ 3,2 k €/Runde im P&L, vor allem Transport aus Nigeria. ROI-Forecast 8,20 %.
  - Erwartete Liefertreue ≈ 85 %. Dalima hat ebenfalls 4 % Free capacity, deshalb in R3 im Tab Forecast vs Ist prüfen.

**Empfehlungen R3 (Werte unten Stand vor Gegenprobe/Spiel-Hinweisen):**
- **Purchasing:** Alle 5 Verträge so lassen, wie in R2 gespielt. Lieferantenvergleich: aktuelle Lieferanten bleiben Bestwahl (Mango: Dalima +2,9 k, Orange: Cabana nur mit angenommenen Konditionen).
- **NO8DO:** Rückkehr auf 92 % lohnt nicht. Sie kostet ≈ +0,04 CI ≈ 3 k, die Grenze liegt bei +0,005 CI (Nutzen ≈ 0,4 k). Stattdessen Mango-SS 2,0 → 2,5 Wo.
- **SCM:** SS 1,5 / 1,5 / 2,0 / 2,5 / 2,0 Wo und Lots 4,0 / 2,0 / 2,1 / 4,4 / 22,2 Wo. Der RM-Bedarf liegt dann bei 860 von 900 Plätzen und Overflow RM fällt weg (−14 k). Das gilt nur, wenn diese Werte wirklich im Spiel stehen; bitte per Screenshot prüfen.
- **Operations:**
  - FG 1.100 Plätze (−3,4 k ggü. 1.200). RM 900 halten.
  - SMED und Training behalten (14 k je Runde). Increase speed bleibt aus.
  - Raw materials inspection kostet ≈ 18 k je Runde; Ops entscheidet.
- **Sales/Finance:** Kunden-Zahlungsziel und Kundenverträge bestätigen. Was ein Bereich im Spiel ändert, trägt er als Δ manuell ein.

**Neuer Ablauf je Runde:**

```
python build_purchasing.py "TFC_-2_1.xlsx;TFC_new.xlsx" TFC_Purchasing_RundeN.xlsx FinanceReport_new.xlsx TFC_Purchasing_Runde(N-1).xlsx
```

Das 4. Argument ist die vom Team gespeicherte Excel der Vorrunde. Daraus archiviert das Skript den Forecast für „Forecast vs Ist“. Die Verträge der letzten Runde stehen im Skript im Block `CUR` und müssen nach jeder Runde nachgezogen werden.

## 4e. Runde 3: Ergebnis und Umstellung auf Extension a (19.11.2026)

**ROI R3 Ist 8,68 %** (R2 7,63 %). Der Forecast im Modell lag bei 8,26 %. Operating profit 304,4 k gegenüber 296,5 k im Forecast, Investment 3,505 Mio. gegenüber 3,591 Mio.

Wo das Ist vom Forecast abwich (FinanceReport R3):

| Position | Forecast | Ist | Abweichung | Ursache / Bewertung |
|---|---|---|---|---|
| Umsatz (contracted) | 2.569,8 k | 2.602,9 k | +33,1 k | nicht modelliert (Sales-Verträge) |
| Bonus/Strafen | 33,4 k | 1,8 k | −31,6 k | Bonus fast weg → Service nur knapp über der Zusage |
| Einkauf inkl. Transport | 836,4 k | 838,8 k | +2,4 k | gut getroffen; Dalima 80,6 k gegenüber NO8DO 75,0 k |
| Flex manpower Produktion | 18,4 k (R2) | 32,7 k | +14,3 k | Overtime gestiegen, nicht modelliert (Frozen period/Intervalle?) |
| Overflow RM | ≈ 0 | 2,1 k | +2,1 k | R2 14,0 k → 2,1 k: Lager-/SS-Plan hat gewirkt |
| Overflow FG | 10,7 k | 6,0 k | −4,7 k | 1.050 Plätze haben sich bewährt |
| Handling Wareneingang flex | 31,2 k (R2) | 16,6 k | −14,6 k | weniger Bestand/Paletten |
| Zinsen und Investment Payment terms | 4,4 k / 59,0 k | −2,7 k / −36,1 k | −7,1 k / −95 k | Kunden-/Lieferanten-Zahlungsziele, nicht modelliert; größter ROI-Hebel R3 |

Was man besser machen könnte:
- **Bonus sichern:** Service-Zusagen und den tatsächlichen Service abgleichen (Sales). −31,6 k Bonus fraß das Umsatzplus fast ganz.
- **Overtime Produktion (+14 k):** Ursache mit dem R3-Export prüfen (Frozen period 2, Produktionsintervalle). Increase speed kostet 15 k je Runde, Overtime 273 €/h.
- **Zahlungsziele:** Sie sind der stärkste Investment-Hebel und gehören in jeden Forecast (Δ manuell).
- Der Export `query_R3.xlsx` war leer (nur Kopfzeilen). Für das R4-Modell wird ein vollständiger R3-Export gebraucht.

**Extension a (S&OP), laut „Levels, extensions and variants“ und „Simulationsvariablen TFC.pdf“:**
- Sales: Promotional pressure, Category management, Forecasting (Forecast höchstens ±10 % zur aktuellen Nachfrage; für alle VPs sichtbar).
- SCM: Production interval tool, Production interval 1–25 Tage, Safety stock Fertigware.
- Operations: Resource selection (Mixer und Abfüllanlagen wählen und Produkte zuordnen).
- Purchasing: Dual sourcing, nur Fruchtkomponenten, 40.000 €/Jahr = 20.000 €/Runde.
- Fakten aus dem Variablen-PDF: RM-Platz 200 €/Jahr; Außenlager 3 €/Palette/Tag; Flex 42 €/h; SMED 20 k/Jahr (−30 % Rüstzeit); Increase speed 30 k/Jahr (+10 % l/h); Präventivwartung klein 1 h/Wo (−30 % Störungen), groß 3 h/Wo (−50 %); Training −40 % Störzeit; Inspektion 2 h je Order line; Schicht = 5 MA à 40 k, Fremdvergabe 84 €/h.

**Modell (build_purchasing.py), schon vorbereitet:**
- Dual sourcing je Fruchtkomponente mit Rechnung: Nutzen höchstens ganzer SS plus Restrisiko × volle Marge. Orange ≈ 16,9 k, Mango ≈ 3,7 k, Vitamin C ≈ 1,1 k je Runde, alle unter 20 k → nein.
- Promotional pressure: Break-even Mehrvolumen ≥ CI-Nachlass ÷ Margenquote (≈ 51 %), also 1 % Nachlass braucht ≥ 2 % Mehrvolumen plus Overtime/Lager.
- Forecast, Category management und Resource selection stehen als offene Zeilen mit Daten und Entscheidungsregel im Modell.

**R3-Export ausgewertet (query_R3.xlsx), Modell `TFC_Purchasing_Runde4.xlsx`:**
- Dalima: 92,9 % geliefert (Zusage 95 %), aber Rejection 6,3 % mit Quality Middle (NO8DO High: 0,5 %). Mango-Verfügbarkeit 98,6 %. CI ≈ 1,0475, abgeleitet aus dem Preis 0,9836 €.
- Planerfüllung 90,8 → 88,1 %, Overtime 2,6 → 4,6 h/Wo, Service aller Kunden 95,0–95,3 % (R2 95,7–96,5 %).
- FG-SS wurde bei Orange PET, Orange/Mango PET und Orange/Mango 1 l auf 1,5 Wo gesenkt; deren FG-Bestand sank um 0,2–0,3 Wo.
- Lots/SS liefen größer als geplant: PET-Bestellung 2,6 statt 2,0 Wo, abgeleiteter SS 1,7 statt 1,0 → RM Ø 693 statt ≈ 536.
- Production interval tool R3 (10/5/10/10/10/10 Tage): 115.519 €/Jahr. Kalibriert: S = 329 € je Lauf, h = 0,184 €/Stk/Jahr, 2,43 Rüst-h je Lauf.

**Empfehlungen R4 (Modell):** Dalima Quality High (Deal: Nutzen ≈ 1,4 k > +0,008 CI ≈ 0,6 k); Safety stock Pack 2,0 / PET 1,0 / Orange 2,1 / Mango 2,0 / Vitamin C 1,0; Lots 4,0 / 2,2 / 2,0 / 4,4 / 10,9; Frozen period 3; FG-SS 2,0 für alle Produkte; Produktionsintervalle 8 / 10 / 10 / 6 / 10 / 10 Tage (Tool ≈ 104,7 k/Jahr); RM 900 halten; FG 1.050; kein Dual sourcing; kein Produkt auslisten (alle mit positivem Beitrag). ROI-Forecast 8,7 %, ohne Promotions und ohne Bonus-Erholung.

## 5. Lessons Learned anderer Teams (Web)

- Größter ROI-Sprung kommt meist in Runde 1–2 durch **Obsoletes runter + Service hoch + Contract Index hoch**; danach Feintuning.
- **Lagerabbau hat Grenzen:** Ein Team senkte in Runde 2 SS und Lot Sizes zu stark → Service 97,8 → 94,9 %, 220 k Strafen.
- **Lieferantenrisiko:** Unzertifizierter Mango-Lieferant → 7 Wochen Stock-out, ROI −6,9 %. Kritische Komponenten (Mango, Vit C) = *Bottleneck*-Items (Kraljic), Orange/PET = *strategisch*.
- **Investitionen** (neue Linie/Mixer, Schichten) nur abgestimmt mit SCM/Sales – sonst senken sie kurzfristig den ROI.
- Spätere Runden können **Events** bringen (Hurrikan bei Orangen-Lieferant, Vitamin-C-Relaunch, Nachfragespitzen).
- Erfolgreiche Teams: Liefertreue Lieferanten > 96 %, Service ~98–99 %, Obsoletes 1–2 %, PPA > 95 %, ROI ~8–11 %.

---

## Quellen

- MIT CTL.SC4x – *The Fresh Connection Introductory Case* (Stückliste, Rollen, Finanzen): https://d37djvu3ytnwxt.cloudfront.net/assets/courseware/v1/e574472d2dfe3cf789114c69ca4180b4/asset-v1:MITx+CTL.SC4x+1T2017+type@asset+block/TFC_Introductory_Case.pdf
- Team-Bericht Advanced Level (Runde 0–6): https://www.slideshare.net/MerveNurTa/fresh-connection-level-2-100300641
- Team 2 Summary: https://www.slideshare.net/MerveNurTa/the-fresh-connection-game
- Plexus Consulting Final Presentation (KPI-Verläufe): https://www.slideshare.net/slideshow/plexus-consulting-final-presentation/59407791
- Fresh Connection Tips: https://www.slideshare.net/slideshow/fresh-connection-tips/91175026
- Buch-Review (Shelf-Life-Logik, Promotions, Sortiment): https://hoannhct.wordpress.com/2019/01/02/the-fresh-connection-review/
- Inchainge – Carbon Footprint Optimization: https://inchainge.com/learning-solutions/carbon-footprint-optimization
