#!/usr/bin/env bash
# Installs Power Query Lite into WPS for Linux. Use "--uninstall" to remove it.
set -euo pipefail
NAME=PowerQueryLite
VER=1.4.0
SRC="$(cd "$(dirname "$0")/.." && pwd)"
ROOT="$HOME/.local/share/Kingsoft/wps/jsaddons"
DEST="$ROOT/${NAME}_${VER}"
mkdir -p "$ROOT"
rm -rf "$ROOT/${NAME}_"*
if [ "${1:-}" != "--uninstall" ]; then
  mkdir -p "$DEST"
  cp -r "$SRC"/index.html "$SRC"/main.js "$SRC"/manifest.xml "$SRC"/ribbon.xml "$SRC"/js "$SRC"/ui "$SRC"/images "$DEST"/
fi
python3 - "$ROOT/publish.xml" "$NAME" "$VER" "${1:-}" <<'PY'
import os, sys, xml.etree.ElementTree as ET
path, name, ver, mode = sys.argv[1:5]
root = None
if os.path.exists(path) and open(path, encoding='utf-8').read().strip():
    root = ET.parse(path).getroot()
if root is None:
    root = ET.Element('jsplugins')
for el in list(root):
    if el.get('name') == name:
        root.remove(el)
if mode != '--uninstall':
    ET.SubElement(root, 'jsplugin', {'name': name, 'type': 'et', 'url': f'{name}_{ver}', 'version': ver,
                                     'enable': 'enable_dev', 'install': 'null', 'customDomain': ''})
ET.ElementTree(root).write(path, encoding='utf-8', xml_declaration=False)
PY
if [ "${1:-}" = "--uninstall" ]; then echo "Removed. Restart WPS."; else
  echo "Installed to $DEST"; echo "Close all WPS windows, then open WPS Spreadsheets and look for the 'Power Query Lite' tab."; fi
