"""Run the real production generation path against fictional input files."""
from pathlib import Path
import json
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from PySide6.QtWidgets import QApplication
import engine


def run_demo():
    app = QApplication.instance() or QApplication([])
    manifest = json.loads((ROOT / 'examples/manifest.json').read_text(encoding='utf-8'))
    review = engine.analyze(ROOT / 'examples/packing.xlsx', ROOT / 'examples/barcodes.xlsx')
    if review.errors:
        raise ValueError('\n'.join(issue.message for issue in review.errors))
    batch = dict(manifest['batch'], colors=str(ROOT / 'examples/colors.xlsx'))
    result = engine.generate(review, ROOT / 'assets/A4双份六行模板.xlsx', ROOT / 'demo-output',
                             make_pdf=False, batch=batch)
    print('Generated:', result.xlsx.relative_to(ROOT))
    print(f'{result.cartons} cartons; {result.qty} pieces; Excel only.')
    return app, review, result


if __name__ == '__main__':
    run_demo()
