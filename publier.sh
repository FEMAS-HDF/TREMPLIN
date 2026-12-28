#!/bin/sh
# Met à jour le numéro de version (les navigateurs ouverts rechargent l'appli tout seuls), vérifie le code, puis publie.
set -e
for f in config.js donnees.js; do node --check "$f"; done
v=$(date -u +%Y%m%d%H%M%S)
printf '{"v":"%s"}\n' "$v" > version.json
sed -i "s/window.BUILD='[0-9]*'/window.BUILD='$v'/; s/\(config\|donnees\)\.js?v=[0-9]*/\1.js?v=$v/g" index.html
git add -A && git -c user.name="Claude (FEMAS HDF)" -c user.email="sebastien.prevost@femas-hdf.fr" commit -qm "${1:-Mise à jour}" && git -c push.negotiate=true push
