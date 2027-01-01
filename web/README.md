# Betriebsstatus Generator (browser version)

`betriebsstatus_generator.html` (repo root) is a single offline file: open it
in Edge or Chrome, drop in the QMetrics .csv, the IM Raw Data Report .xlsx,
optionally the Beschwerde .xlsx and (the first time) the PowerPoint template,
enter KSL 4 and download the deck. Nothing is uploaded anywhere; the template
is kept in the browser for the next run.

It uses the same rules as `betriebsstatus_report.py` and produces the same
deck. After changing `engine.js` or `app.html`, rebuild the single file:

    python web/build.py

Library (in `vendor/`): JSZip 3.10.1 (MIT). Excel files are read and written by
the small reader in `engine.js`; no other library is used.
