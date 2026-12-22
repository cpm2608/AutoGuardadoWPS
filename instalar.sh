#!/usr/bin/env bash
set -euo pipefail

# Instalador / desinstalador de AutoGuardadoWPS 1.1.0 para WPS Office en Linux (sin sudo).
# Instala el JS Add-in (wps, et, wpp) y el servicio local de reparación XLSX para Excel 365.

BASE_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
VERSION="1.1.0"
JSADDONS_DIR="${HOME}/.local/share/Kingsoft/wps/jsaddons"
ADDON_DST="${JSADDONS_DIR}/AutoGuardadoWPS_${VERSION}"
PUBLISH_XML="${JSADDONS_DIR}/publish.xml"
SYSTEMD_DIR="${HOME}/.config/systemd/user"
SERVICE_NAME="autoguardado-wps-repair.service"
SERVICE_FILE="${SYSTEMD_DIR}/${SERVICE_NAME}"

if [[ "${1:-}" == "--uninstall" ]]; then
  if command -v systemctl >/dev/null 2>&1; then
    systemctl --user disable --now "${SERVICE_NAME}" 2>/dev/null || true
  fi
  rm -f "${SERVICE_FILE}"
  if command -v systemctl >/dev/null 2>&1; then
    systemctl --user daemon-reload 2>/dev/null || true
  fi
  rm -rf "${JSADDONS_DIR}/AutoGuardadoWPS" "${JSADDONS_DIR}/AutoGuardadoWPS_"*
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
  echo "AutoGuardadoWPS y el servicio de reparación XLSX fueron desinstalados."
  echo "Reinicia WPS Office para aplicar los cambios."
  exit 0
fi

echo "==> 1/4 Copiando archivos del complemento en ${ADDON_DST}..."
mkdir -p "${JSADDONS_DIR}"
rm -rf "${JSADDONS_DIR}/AutoGuardadoWPS" "${JSADDONS_DIR}/AutoGuardadoWPS_"*
cp -r "${BASE_DIR}/addon" "${ADDON_DST}"
mkdir -p "${ADDON_DST}/service"
cp -f "${BASE_DIR}/service/xlsx_repair_service.py" "${ADDON_DST}/service/xlsx_repair_service.py"
chmod +x "${ADDON_DST}/service/xlsx_repair_service.py"

echo "==> 2/4 Registrando wps, et y wpp en ${PUBLISH_XML}..."
python3 - "${PUBLISH_XML}" "${ADDON_DST}" "${VERSION}" <<'PY'
import sys, xml.etree.ElementTree as ET
from pathlib import Path

pub = Path(sys.argv[1])
addon_dir = Path(sys.argv[2])
ver = sys.argv[3]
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

for elem in list(root):
    if elem.attrib.get("name") == "AutoGuardadoWPS":
        root.remove(elem)

for app in ("wps", "et", "wpp"):
    ET.SubElement(root, "jsplugin", {
        "name": "AutoGuardadoWPS",
        "type": app,
        "url": url,
        "version": ver,
        "enable": "enable_dev",
    })

ET.indent(tree, space="  ")
tree.write(pub, encoding="UTF-8", xml_declaration=True)
PY

echo "==> 3/4 Configurando servicio local de reparación XLSX (127.0.0.1:18765)..."
mkdir -p "${SYSTEMD_DIR}"
cat > "${SERVICE_FILE}" <<EOF
[Unit]
Description=Servicio local AutoGuardadoWPS para reparar XLSX/XLSM (Excel 365)

[Service]
Type=simple
ExecStart=/usr/bin/python3 ${ADDON_DST}/service/xlsx_repair_service.py --serve
Restart=on-failure
RestartSec=3

[Install]
WantedBy=default.target
EOF

echo "==> 4/4 Activando servicio de usuario..."
if command -v systemctl >/dev/null 2>&1; then
  systemctl --user daemon-reload
  systemctl --user enable --now "${SERVICE_NAME}"
  systemctl --user is-active --quiet "${SERVICE_NAME}" && echo "  [OK] Servicio activo en http://127.0.0.1:18765" || echo "  [AVISO] No se pudo verificar el servicio; revisa: systemctl --user status ${SERVICE_NAME}"
else
  echo "  [AVISO] systemctl no disponible; puedes iniciar el servicio manualmente con:"
  echo "    python3 ${ADDON_DST}/service/xlsx_repair_service.py --serve &"
fi

echo ""
echo "AutoGuardadoWPS ${VERSION} instalado correctamente."
echo "Cierra procesos antiguos de WPS (pkill -f /opt/kingsoft/wps-office/office6/) y vuelve a abrirlo."
echo "Para desinstalar: bash \"$0\" --uninstall"
