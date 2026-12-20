#!/bin/sh
# Build the file the phone loads: app.js (source, edit this) -> app.min.js (smaller, loaded by index.html)
# Needs: npm i -g terser   (or npx terser)
set -e
npx --yes terser app.js -c passes=2 -m --ecma 2022 -o app.min.js
echo "app.min.js: $(wc -c < app.min.js) bytes"
