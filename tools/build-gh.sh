#!/bin/sh
# Wraps the artifact source (no doctype/head) into a standalone page for GitHub Pages,
# with the tags that let phones install it as a full-screen home-screen app.
set -e
SRC=${1:-index.html}; OUT=${2:-gh/index.html}
{ printf '%s\n' '<!doctype html>' '<html lang="en">' '<head>' '<meta charset="utf-8">' \
  '<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no,viewport-fit=cover">' \
  '<link rel="manifest" href="manifest.webmanifest">' \
  '<meta name="theme-color" content="#24082f">' \
  '<meta name="mobile-web-app-capable" content="yes">' \
  '<meta name="apple-mobile-web-app-capable" content="yes">' \
  '<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">' \
  '<meta name="apple-mobile-web-app-title" content="Ether Wars">' \
  '<link rel="apple-touch-icon" href="icons/icon-180.png">' \
  '<link rel="icon" type="image/png" href="icons/icon-192.png">' \
  '<style>html,body{margin:0;padding:0}</style>'
  cat "$SRC"; printf '\n</html>\n'; } > "$OUT"
