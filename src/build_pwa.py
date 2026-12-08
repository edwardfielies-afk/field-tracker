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
# "Install app" banner (installable version only; hidden when already opened from the home-screen icon)
install_css = '''<style>
  .install { display: flex; align-items: center; gap: 10px; background: #e8f0fe; color: #174ea6; border: 1px solid #c6dafc; }
  .install img { width: 40px; height: 40px; border-radius: 10px; flex: none; }
  .install .txt { flex: 1; font-size: 14px; } .install .txt b { display: block; font-size: 15px; color: #1d2733; }
  .install .go { border: 0; border-radius: 8px; padding: 10px 14px; background: var(--brand); color: #fff; font-weight: 600; font-size: 15px; }
  .install .x { border: 0; background: none; color: #66727f; font-size: 22px; padding: 4px 6px; line-height: 1; }
  .steps { margin: 0 0 6px; padding-left: 22px; font-size: 16px; line-height: 1.5; } .steps li { margin-bottom: 8px; }
  .shareicon { display: inline-block; vertical-align: -3px; }
</style>
</head>'''
assert s.count('</head>') == 1
s = s.replace('</head>', install_css)
install_html = '''<main>
  <div class="card install hidden" id="installBar">
    <img src="icon-192.png" alt="">
    <div class="txt"><b>Put Field Tracker on your phone</b>Tap Install once. Next time just tap the icon.</div>
    <button class="go" onclick="installApp()">Install</button>
    <button class="x" aria-label="Not now" onclick="installLater()">&times;</button>
  </div>
  <div class="sheet hidden" id="installSheet" onclick="if (event.target === this) this.classList.add('hidden')">
    <div>
      <h3>Add Field Tracker to your home screen</h3>
      <ol class="steps" id="installSteps"></ol>
      <button class="btn" style="margin-top:10px" onclick="document.getElementById('installSheet').classList.add('hidden')">OK</button>
    </div>
  </div>'''
assert s.count('<main>') == 1
s = s.replace('<main>', install_html)
sw_reg = '''<script>
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');
  (function () {
    var ua = navigator.userAgent, ios = /iPhone|iPad|iPod/.test(ua) || (/Macintosh/.test(ua) && 'ontouchend' in document);
    var android = /Android/.test(ua), deferred = null;
    var installed = window.matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
    var bar = document.getElementById('installBar');
    function snoozed() { return Date.now() < Number(localStorage.getItem('ft_installLater') || 0); }
    function show() { if (!installed && !snoozed()) bar.classList.remove('hidden'); }
    window.installLater = function () { localStorage.setItem('ft_installLater', Date.now() + 3 * 864e5); bar.classList.add('hidden'); };
    var share = '<svg class="shareicon" width="18" height="20" viewBox="0 0 18 20" fill="none" stroke="#1a73e8" stroke-width="2"><path d="M9 13V2M5 5.5 9 1.5l4 4M4 9H2v10h14V9h-2"/></svg>';
    window.installApp = function () {
      if (deferred) {
        deferred.prompt();
        deferred.userChoice.then(function (c) { if (c.outcome === 'accepted') bar.classList.add('hidden'); });
        deferred = null;
        return;
      }
      var steps = ios
        ? ['Open this page in <b>Safari</b> (if it opened inside WhatsApp or another app, tap the menu and choose Open in Safari).',
           'Tap the <b>Share</b> button ' + share + ' at the bottom (or top) of the screen.',
           'Scroll down and tap <b>Add to Home Screen</b>, then <b>Add</b>.']
        : ['Open this page in <b>Chrome</b>.',
           'Tap the <b>&#8942;</b> menu at the top right.',
           'Tap <b>Install app</b> or <b>Add to Home screen</b>, then <b>Install</b>.'];
      document.getElementById('installSteps').innerHTML = steps.map(function (t) { return '<li>' + t + '</li>'; }).join('') +
        '<li>A <b>Field Tracker</b> icon appears on your home screen. Use it from now on (it works with no signal).</li>';
      document.getElementById('installSheet').classList.remove('hidden');
    };
    window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); deferred = e; show(); });
    window.addEventListener('appinstalled', function () { installed = true; bar.classList.add('hidden'); });
    if (ios) show();
    // Android browsers that never offer the one-tap install (e.g. a link opened inside WhatsApp): show the menu steps instead.
    else if (android) setTimeout(function () { if (!deferred) show(); }, 4000);
  })();
</script>
</body>'''
assert s.count('</body>') == 1
s = s.replace('</body>', sw_reg)
open(os.path.join(out, 'index.html'), 'w').write(s)
ver = hashlib.sha256(s.encode()).hexdigest()[:10]
sw = open(os.path.join(here, 'sw.template.js')).read().replace('__VERSION__', ver)
open(os.path.join(out, 'sw.js'), 'w').write(sw)
print('built', ver)
