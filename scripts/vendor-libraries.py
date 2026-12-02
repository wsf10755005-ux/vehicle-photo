import base64
import hashlib
import io
import json
import tarfile
import urllib.request
from pathlib import Path

project = Path(__file__).resolve().parents[1]
vendor = project / 'dist' / 'vendor'
vendor.mkdir(parents=True, exist_ok=True)
versions = {}
for name, version, asset in [('jszip', '3.10.1', 'jszip.min.js'), ('docx-preview', '0.3.7', 'docx-preview.min.js')]:
    metadata = json.load(urllib.request.urlopen(f'https://registry.npmjs.org/{name}/{version}', timeout=30))
    package = urllib.request.urlopen(metadata['dist']['tarball'], timeout=60).read()
    algorithm, expected = metadata['dist']['integrity'].split('-', 1)
    assert algorithm == 'sha512'
    assert base64.b64encode(hashlib.sha512(package).digest()).decode() == expected
    with tarfile.open(fileobj=io.BytesIO(package), mode='r:gz') as archive:
        (vendor / asset).write_bytes(archive.extractfile('package/dist/' + asset).read())
        license_name = next(path for path in archive.getnames() if path.lower() in ('package/license', 'package/license.txt', 'package/license.md', 'package/license.markdown'))
        (vendor / (name + '-LICENSE.txt')).write_bytes(archive.extractfile(license_name).read())
    versions[name] = {'version': version, 'integrity': metadata['dist']['integrity']}
(vendor / 'versions.json').write_text(json.dumps(versions, indent=2), encoding='utf-8')
print('Vendored JSZip and docx-preview; npm integrity verified; no runtime CDN dependency.')
