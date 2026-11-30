import sys
import os

# Import app dari api.index
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from api.index import app

if __name__ == "__main__":
    print("=" * 60)
    print("  Aplikasi Otomatisasi Rekap POS WDF Berjalan Lokal!")
    print("  Buka browser di: http://127.0.0.1:5000")
    print("=" * 60)
    app.run(host="127.0.0.1", port=5000, debug=True)
