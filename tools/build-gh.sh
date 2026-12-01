#!/bin/sh
# Wraps the artifact source (no doctype/head) into a standalone page for GitHub Pages.
set -e
SRC=${1:-index.html}; OUT=${2:-gh/index.html}
{ printf '<!doctype html>\n<html lang="en">\n<head>\n<meta charset="utf-8">\n<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">\n<style>html,body{margin:0;padding:0}</style>\n'; cat "$SRC"; printf '\n</html>\n'; } > "$OUT"
