"""Generate importable .bas files without modifying UTF-8 repository sources."""
from pathlib import Path
import sys


def export(destination):
    root = Path(__file__).resolve().parent
    files = {}
    for name in ('Module1', 'Module2'):
        source = (root / f'{name}.bas').read_text(encoding='utf-8-sig')
        if not source.startswith('Option Explicit\n'):
            raise ValueError(f'{name}: expected Option Explicit at the start of the module')
        text = f'Attribute VB_Name = "{name}"\n' + source
        files[name] = text.replace('\n', '\r\n').encode('cp1252')
    destination.mkdir(parents=True, exist_ok=False)
    for name, data in files.items():
        (destination / f'{name}.bas').write_bytes(data)


if __name__ == '__main__':
    export(Path(sys.argv[1]) if len(sys.argv) > 1 else Path('vba-import'))
