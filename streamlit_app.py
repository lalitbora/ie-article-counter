"""
The Indian Express - Google Search Console (GSC) Analytics Pro
Cloud Entry Point for Streamlit Community Cloud
"""
import os
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
GSC_DIR = os.path.join(BASE_DIR, "GSC Dashboard")

if GSC_DIR not in sys.path:
    sys.path.insert(0, GSC_DIR)

# Switch working directory to GSC Dashboard folder
os.chdir(GSC_DIR)

# Execute main GSC application
app_file = os.path.join(GSC_DIR, "app.py")
with open(app_file, "r", encoding="utf-8") as f:
    code = compile(f.read(), app_file, "exec")
    exec(code, {"__file__": app_file, "__name__": "__main__"})
