#!/bin/bash
# MH Production Dashboard - Morning Update Script

echo "⚙️ Regenerating losses data..."
python3 generate_losses_json.py

echo "📊 Exporting daily production and flare trends..."
python3 export_all_tabs.py

echo "📈 Exporting complex-wise production trends..."
python3 export_complex_trends.py

echo "📈 Regenerating gains and losses complete data..."
python3 generate_gains_losses_json.py

echo "🚀 Pushing updates to GitHub..."
git add losses_data.json production_daily.json flare_data.json complex_trends.json gains_losses_complete_data.json
git commit -m "Morning DPR update: $(date +%Y-%m-%d)"
git push

echo "✅ SUCCESS! Dashboard is fully updated locally and online."
