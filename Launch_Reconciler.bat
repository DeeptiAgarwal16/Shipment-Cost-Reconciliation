@echo off
cd /d "%~dp0"
echo Starting Monthly Shipment Cost Reconciler...
python -m streamlit run app.py
pause
