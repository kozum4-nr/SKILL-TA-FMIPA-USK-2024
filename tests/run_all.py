"""Minimal local test runner, also runs on systems without pytest."""
from pathlib import Path
from tempfile import TemporaryDirectory
import runpy
count=0
for f in sorted(Path(__file__).parent.glob('test_*.py')):
    suite=runpy.run_path(str(f))
    for n in sorted(x for x in suite if x.startswith('test_')):
        with TemporaryDirectory() as d:
            suite[n](Path(d))
            count+=1
            print('PASS',n)
print(f'{count} tests passed')
