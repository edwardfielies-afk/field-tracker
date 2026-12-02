# Field Tracker

Phone app for maintenance teams. Tasks, status, GPS, photos and street addresses go to a Google Sheet.

This repository hosts the **installable, offline version** of the app on GitHub Pages. Once a worker has opened it on their phone (and ideally added it to the home screen), it opens with no signal at all. Updates and photos wait on the phone and send when there's signal (or Wi-Fi only, if the worker chooses).

- `index.html`, `sw.js`, `manifest.webmanifest`, icons: the hosted app (generated)
- `src/`: Google Apps Script source (`Code.gs`, `Index.html`), setup guide, and `build_pwa.py`, which regenerates the hosted app from `src/Index.html`
