# Betriebsstatus Generator (browser version)

`betriebsstatus_generator.html` (repo root) is a single offline file: open it
in Edge or Chrome, drop in the QMetrics .csv, the IM Raw Data Report .xlsx,
and optionally the Beschwerde .xlsx (the PowerPoint template is built in),
enter KSL 4 and download the deck. Nothing is uploaded anywhere and nothing
is stored in the browser. A different template can be dropped in for one run;
to change the built-in one, replace the template in the repo root and rebuild.

PDF: choose "PDF" on the page, then double-click `Betriebsstatus PDF.bat`
(repo root, or downloaded once from the page). It uses the PowerPoint installed
on the PC to save the newest Betriebsstatus deck in Downloads as PDF, so the
PDF matches the deck exactly. Dragging a .pptx onto the .bat converts that one.

It uses the same rules as `betriebsstatus_report.py` and produces the same
deck. After changing `engine.js` or `app.html`, rebuild the single file:

    python web/build.py

Library (in `vendor/`): JSZip 3.10.1 (MIT). Excel files are read and written by
the small reader in `engine.js`; no other library is used.
