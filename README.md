# NLRS Naamgenerator

Snel de juiste naam voor Revit-objecten conform de NLRS.

**Website: https://arjanpeeters.github.io/NLRS_naamgeving/**

De site is een webversie van de
[Naamgenerator NLRS (Excel)](https://github.com/RevitStandards/NLRS_Revit_Settings/blob/main/Naamgenerator_NLRS-3.1.1.xlsx)
van de Revit Standards Foundation. Hij is volledig statisch: geen server, geen build.

## Lokaal draaien

Open `index.html` in een browser.

## Bijwerken na een nieuwe versie van de Excel

1. Zet de nieuwe `Naamgenerator_NLRS-*.xlsx` in deze map
2. `pip install openpyxl`
3. `python build_data.py` — schrijft `data.js`
4. `node test.js` — controleert dat elke generator dezelfde naam geeft als de formule in de Excel
5. Commit en push; GitHub Pages werkt de site vanzelf bij
