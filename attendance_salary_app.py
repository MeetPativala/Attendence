from pathlib import Path
import subprocess
import sys


if __name__ == "__main__":
    app_path = Path(__file__).with_name("streamlit_app.py")
    raise SystemExit(subprocess.call([sys.executable, "-m", "streamlit", "run", str(app_path)]))
