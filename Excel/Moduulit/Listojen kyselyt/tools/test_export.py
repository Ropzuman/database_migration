"""Check the frozen import files against the hashes from the 1.5.4 baseline."""
import hashlib
from pathlib import Path
import subprocess
import sys
import tempfile

expected = {
    'Module1.bas': '8ec02e3cf390c13290193ebe654b3e98ea943f3c14cbf5485db469c280f71ddb',
    'Module2.bas': '65603095426f8a2feda54ebc4d1c84c3f7f5b692f381da5eef7b2e5d7d3a5ff1',
}
with tempfile.TemporaryDirectory() as work:
    folder = Path(work) / 'vba-import'
    subprocess.run([sys.executable, Path(__file__).resolve().parents[1] / 'export_vba.py', folder], check=True)
    for name, digest in expected.items():
        assert hashlib.sha256((folder / name).read_bytes()).hexdigest() == digest, name
print('VBA export matches both 1.5.4 baseline files')
