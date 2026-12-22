#!/usr/bin/env bash
set -euo pipefail

# Instalador / desinstalador de AutoGuardadoWPS para WPS Office en Linux (sin sudo).
# Registra el complemento para Writer (wps), Spreadsheets (et) y Presentation (wpp)
# en ~/.local/share/Kingsoft/wps/jsaddons/publish.xml sin borrar otros complementos.

BASE_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
JSADDONS_DIR="${HOME}/.local/share/Kingsoft/wps/jsaddons"
ADDON_DST="${JSADDONS_DIR}/AutoGuardadoWPS_1.0.0"
PUBLISH_XML="${JSADDONS_DIR}/publish.xml"

if [[ "${1:-}" == "--uninstall" ]]; then
  rm -rf "${ADDON_DST}" "${JSADDONS_DIR}/AutoGuardadoWPS"
  if [[ -f "${PUBLISH_XML}" ]]; then
    python3 - "${PUBLISH_XML}" <<'PY'
import sys, xml.etree.ElementTree as ET
from pathlib import Path
p = Path(sys.argv[1])
try:
    tree = ET.parse(p)
    root = tree.getroot()
    for elem in list(root):
        if elem.attrib.get("name") == "AutoGuardadoWPS":
            root.remove(elem)
    ET.indent(tree, space="  ")
    tree.write(p, encoding="UTF-8", xml_declaration=True)
except Exception as e:
    print(f"Aviso: no se pudo actualizar {p}: {e}")
PY
  fi
  echo "AutoGuardadoWPS desinstalado. Reinicia WPS Office para aplicar los cambios."
  exit 0
fi

echo "==> Copiando archivos del complemento en ${ADDON_DST}..."
mkdir -p "${JSADDONS_DIR}"
rm -rf "${ADDON_DST}" "${JSADDONS_DIR}/AutoGuardadoWPS"
cp -r "${BASE_DIR}/addon" "${ADDON_DST}"

echo "==> Registrando wps, et y wpp en ${PUBLISH_XML}..."
python3 - "${PUBLISH_XML}" "${ADDON_DST}" <<'PY'
import sys, xml.etree.ElementTree as ET
from pathlib import Path

pub = Path(sys.argv[1])
addon_dir = Path(sys.argv[2])
url = addon_dir.as_uri() + "/"

if pub.exists():
    try:
        tree = ET.parse(pub)
        root = tree.getroot()
    except Exception:
        root = ET.Element("jsplugins")
        tree = ET.ElementTree(root)
else:
    root = ET.Element("jsplugins")
    tree = ET.ElementTree(root)

# Eliminar registros previos de AutoGuardadoWPS para evitar duplicados
for elem in list(root):
    if elem.attrib.get("name") == "AutoGuardadoWPS":
        root.remove(elem)

for app in ("wps", "et", "wpp"):
    ET.SubElement(root, "jsplugin", {
        "name": "AutoGuardadoWPS",
        "type": app,
        "url": url,
        "version": "1.0.0",
        "enable": "enable_dev",
    })

ET.indent(tree, space="  ")
tree.write(pub, encoding="UTF-8", xml_declaration=True)
PY

echo ""
echo "AutoGuardadoWPS instalado correctamente."
echo "Cierra y vuelve a abrir WPS Office (Writer, Spreadsheets o Presentation)."
echo "Para desinstalar: bash \"$0\" --uninstall"
