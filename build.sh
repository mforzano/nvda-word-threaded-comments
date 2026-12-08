#!/bin/sh
# Builds the add-on package from the addon folder.
set -e
version=$(sed -n 's/^version = //p' addon/manifest.ini)
out="wordThreadedComments-$version.nvda-addon"
rm -f "$out"
(cd addon && zip -qrX "../$out" manifest.ini globalPlugins -x '*__pycache__*')
echo "$out"
