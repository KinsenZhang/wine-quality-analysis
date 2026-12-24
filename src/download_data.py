"""Download the UCI Wine Quality data (red and white) locally."""
from pathlib import Path
import urllib.request

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
DATA.mkdir(parents=True, exist_ok=True)

FILES = {
    "winequality-red.csv": "https://archive.ics.uci.edu/ml/machine-learning-databases/wine-quality/winequality-red.csv",
    "winequality-white.csv": "https://archive.ics.uci.edu/ml/machine-learning-databases/wine-quality/winequality-white.csv",
}

for name, url in FILES.items():
    target = DATA / name
    if target.exists() and target.stat().st_size > 0:
        print(f"exists: {name} ({target.stat().st_size} bytes)")
        continue
    urllib.request.urlretrieve(url, target)
    print(f"downloaded: {name} ({target.stat().st_size} bytes)")
