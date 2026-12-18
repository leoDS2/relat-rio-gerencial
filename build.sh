#!/bin/sh
# $1 = mode: cdn | local
if [ "$1" = local ]; then X='<script src="node_modules/xlsx/dist/xlsx.full.min.js"></script><script src="node_modules/exceljs/dist/exceljs.min.js"></script><script>window.PDF_LIBS=["node_modules/jspdf/dist/jspdf.umd.min.js","node_modules/html2canvas/dist/html2canvas.min.js"]</script>'; OUT=test.html
else X='<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script><script src="https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js"></script><script>window.PDF_LIBS=["https://cdn.jsdelivr.net/npm/jspdf@4.2.1/dist/jspdf.umd.min.js","https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js"]</script>'; OUT=index.html; fi
{ cat src/page_head.html; echo "$X"; echo '<script>'; cat src/core.js; echo '</script><script>'; cat src/page_app.js; echo '</script>'; echo '</body></html>'; } > $OUT
