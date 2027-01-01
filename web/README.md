# Betriebsstatus Generator (browser version)

`betriebsstatus_generator.html` (repo root) is a single offline file: open it
in Edge or Chrome, drop in the QMetrics .csv, the IM Raw Data Report .xlsx,
and optionally the Beschwerde .xlsx (the PowerPoint template is built in),
enter KSL 4 and download the deck. Nothing is uploaded anywhere and nothing
is stored in the browser. A different template can be dropped in for one run;
to change the built-in one, replace the template in the repo root and rebuild.

PDF: choose "PDF" on the page. The PDF is made in the browser from
`pdf_layer/static.pdf` (the built-in template's slides without the daily
values, rendered once by LibreOffice with the Ubuntu font) with today's values
drawn on top at the places measured in `pdf_layer/layout.json`. It only works
with the built-in template. When the template changes, redo the layer
(needs LibreOffice, the Ubuntu font, python-pptx and pdfminer.six), then rebuild:

    python web/pdf_layer.py
    python web/build.py

It uses the same rules as `betriebsstatus_report.py` and produces the same
deck. After changing `engine.js` or `app.html`, rebuild the single file:

    python web/build.py

Libraries (in `vendor/`): JSZip 3.10.1 (MIT), pdf-lib 1.17.1 (MIT),
@pdf-lib/fontkit 1.1.1 (MIT). Excel files are read and written by the small
reader in `engine.js`. Fonts (in `fonts/`): Ubuntu, subset, Ubuntu Font Licence
(`fonts/UFL.txt`).
