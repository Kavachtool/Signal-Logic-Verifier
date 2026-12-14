#!/bin/sh
# Builds the app from the files in src/:
#   ../index.html + ../app.js        the web version (HTML page + JavaScript file)
#   ../apps-script/Index.html        the Google Apps Script version (one file, needed by Apps Script)
cd "$(dirname "$0")"
{ cat head.html; echo '<script src="app.js"></script></body></html>'; } > ../index.html
{ echo '{'; cat core.js xls.js kavach.js ui.js rm.js; echo '}'; } > ../app.js
{ cat head.html; echo '<script>'; cat ../app.js; echo '</script></body></html>'; } > ../apps-script/Index.html
