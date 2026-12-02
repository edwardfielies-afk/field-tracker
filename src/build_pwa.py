"""Builds the installable offline app (pwa/) from Index.html. Run: python3 build_pwa.py"""
import hashlib, json, os
API = 'https://script.google.com/macros/s/AKfycbxKFBq5awgik3ZGpgfSknH-qOE0RCdxk7T7xxkR_D1R5GOhdRc1SrANWVflCkuZbXbmww/exec'
here = os.path.dirname(os.path.abspath(__file__)); out = os.path.join(here, 'pwa')
s = open(os.path.join(here, 'Index.html')).read()
head_add = f'''<title>Field Tracker</title>
<meta name="theme-color" content="#1a73e8">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-title" content="Field Tracker">
<link rel="manifest" href="manifest.webmanifest">
<link rel="icon" href="icon-192.png">
<link rel="apple-touch-icon" href="icon-192.png">
<script>window.FT_API = {json.dumps(API)};</script>'''
assert s.count('<base target="_top">') == 1
s = s.replace('<base target="_top">', head_add)
sw_reg = '''<script>
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');
</script>
</body>'''
assert s.count('</body>') == 1
s = s.replace('</body>', sw_reg)
open(os.path.join(out, 'index.html'), 'w').write(s)
ver = hashlib.sha256(s.encode()).hexdigest()[:10]
sw = open(os.path.join(here, 'sw.template.js')).read().replace('__VERSION__', ver)
open(os.path.join(out, 'sw.js'), 'w').write(sw)
print('built', ver)
