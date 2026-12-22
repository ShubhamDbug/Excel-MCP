"""Reject accidental local files in either release archive."""
from pathlib import Path
from tarfile import open as tar_open
from zipfile import ZipFile

for pattern, opener in [('*.tar.gz',tar_open), ('*.whl',ZipFile)]:
    archive=max(Path('dist').glob(pattern),key=lambda p:p.stat().st_mtime)
    with opener(archive) as f:
        names=f.namelist() if pattern.endswith('whl') else f.getnames()
        assert any(n.endswith('excel_mcp/examples.json') for n in names)
        for name in names:
            assert not set(Path(name).parts).intersection({'artifacts','.venv','.git','__pycache__'}),name
            assert not name.endswith(('.log','.jsonl','.pyc','.xlsx','.xlsm','.tmp')),name
        print(archive,len(names),'entries checked')
