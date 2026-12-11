"""Gör modulerna i bygg/ importerbara i proven (t.ex. `import varden`)."""
import sys
from pathlib import Path

BYGG = Path(__file__).resolve().parents[1]
if str(BYGG) not in sys.path:
    sys.path.insert(0, str(BYGG))
