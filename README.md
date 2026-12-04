# Calorie Calendar

Files: index.html, style.css, app.js (+ data.xlsx if not using Google Sheets)

## Sheet columns (first tab, one row per item)
Date | Meal | Item | Kcal

## Weight tracking
Add a row with Meal = Weight. Put your weight in kg in the Kcal column:
2026-12-01 | Weight | Start weight | 82.5
- The earliest Weight row in a month is that month's start weight.
- If a month has none, the latest earlier weigh-in is used.
- Extra weigh-ins show as "Latest weigh-in".
- Estimate = start weight - (maintenance - avg daily intake) x days / 7700.
  Today's unfinished day is left out of the average.

## Settings (top of app.js)
maintenance, yellowTolerancePercent, kcalPerKg, shortDateOrder, source.

## Deploy
Push to GitHub > Settings > Pages > Deploy from branch (main, / root).
