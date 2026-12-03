# Calorie Calendar

Static site: index.html + style.css + app.js + data.xlsx

## Excel format (first sheet, one row per food item)
Date | Meal | Item | Kcal
2026-12-03 | Breakfast | Fruits | 500

Type dates as text yyyy-mm-dd (or use real Excel dates). Add rows daily, then commit data.xlsx.

## Settings
Edit CONFIG at the top of app.js: maintenance calories, yellow tolerance %, data source.

## Google Sheet instead of Excel
File > Share > Publish to web > pick the sheet + "CSV" > Publish.
Paste the link into CONFIG.source. Updates show without redeploying.

## Deploy
Push to GitHub > Settings > Pages > Deploy from branch (main, / root).
