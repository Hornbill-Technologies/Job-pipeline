#!/usr/bin/env python3
"""Build the Teams app package.
Usage: python3 make-package.py https://your-host/path/
The URL is where index.html is hosted (must end with /)."""
import sys, json, zipfile, os
from urllib.parse import urlparse
if len(sys.argv) != 2: sys.exit(__doc__)
base = sys.argv[1] if sys.argv[1].endswith('/') else sys.argv[1] + '/'
u = urlparse(base)
if u.scheme != 'https': sys.exit('The URL must start with https://')
here = os.path.dirname(os.path.abspath(__file__))
m = open(os.path.join(here, 'manifest.template.json')).read().replace('{{BASE_URL}}', base).replace('{{HOST}}', u.netloc)
json.loads(m)
out = os.path.join(here, 'JobPipeline-teams-app.zip')
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('manifest.json', m)
    z.write(os.path.join(here, 'color.png'), 'color.png')
    z.write(os.path.join(here, 'outline.png'), 'outline.png')
print('Created', out)
