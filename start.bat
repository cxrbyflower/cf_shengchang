@echo off
cd /d C:\Users\Administrator\WorkBuddy\20260407180733\logistics_card_system
python -m streamlit run app.py --server.port=8501 > streamlit.log 2>&1
