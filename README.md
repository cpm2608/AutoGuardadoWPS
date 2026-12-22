# AutoGuardadoWPS (Linux)

Complemento **JS Add-in** offline para **WPS Office 12.x en Linux** que agrega una pestaña **Autoguardado** en **Writer** (`wps`), **Spreadsheets** (`et`) y **Presentation** (`wpp`) para:

1. **Guardar periódicamente** los documentos locales modificados.
2. **Reparar automáticamente archivos `.xlsx` y `.xlsm`** para evitar el aviso de *archivo dañado* al abrirlos en **Microsoft Excel 365** (integrando la lógica de reparación OpenXML de `ExcelTotal`).

## Características

- **Grupo `Autoguardado local`:**
  - **Autoguardado** (botón activar/desactivar).
  - **Guardar ahora** (guarda inmediatamente los documentos locales con cambios pendientes).
  - **Configurar** (intervalo `1–120` min, activar/desactivar reparación automática XLSX, estado del servicio local y horas del último guardado/reparación).
- **Grupo `Compatibilidad Excel`:**
  - **Auto-reparar XLSX** (activado por defecto; ejecuta la reparación tras cada guardado automático o manual).
  - **Reparar para Excel** (repara al instante el libro `.xlsx`/`.xlsm` activo).
- **Servicio local seguro (`127.0.0.1:18765`, sin dependencias externas ni `sudo`):**
  - **Tablas (`xl/tables/table*.xml`):** ajusta `<autoFilter ref="...">` cuando `totalsRowCount="1"` y corrige rangos de `SUBTOTAL(109, ...)`.
  - **Hojas (`xl/worksheets/sheet*.xml`):** limpia validaciones de datos conflictivas (`dataValidation`) y celdas fantasma de tablas dinámicas.
  - **Tablas dinámicas (`xl/pivotTables/pivotTable*.xml`):** agrega namespaces `mc:Ignorable="x14"` / `xmlns:x14`, inyecta `fillDownLabels="1"`, recorta columnas vacías sobrantes y quita `<colFields><field x="-2"/></colFields>`.
  - **Power Query:** guarda un snapshot previo antes de guardar y reinyecta partes omitidas (`customXml`, `connections.xml`, `queryTable`, `xl/model/`), fusionando `_rels/.rels`, `xl/_rels/workbook.xml.rels` y `[Content_Types].xml`.
- Respeta otros complementos ya registrados en `~/.local/share/Kingsoft/wps/jsaddons/publish.xml`.

## Instalación en un solo comando (no requiere `sudo`)

### Debian / Ubuntu
```bash
(sudo apt-get update -qq && sudo apt-get install -y curl tar python3 && TMP="$(mktemp -d)" && trap 'rm -rf "$TMP"' EXIT && curl -fsSL https://github.com/cpm2608/AutoGuardadoWPS/archive/refs/heads/main.tar.gz | tar -xz -C "$TMP" && bash "$TMP/AutoGuardadoWPS-main/instalar.sh")
```

### Red Hat / Fedora
```bash
(sudo dnf install -y curl tar python3 && TMP="$(mktemp -d)" && trap 'rm -rf "$TMP"' EXIT && curl -fsSL https://github.com/cpm2608/AutoGuardadoWPS/archive/refs/heads/main.tar.gz | tar -xz -C "$TMP" && bash "$TMP/AutoGuardadoWPS-main/instalar.sh")
```

> Si ya tienes `curl`, `tar` y `python3`, puedes omitir la parte de `apt-get`/`dnf` y no necesitarás `sudo`.

## Uso por línea de comandos (reparación manual)

También puedes reparar cualquier `.xlsx` o `.xlsm` directamente sin abrir WPS:
```bash
python3 ~/.local/share/Kingsoft/wps/jsaddons/AutoGuardadoWPS_1.1.0/service/xlsx_repair_service.py /ruta/al/archivo.xlsx
```

## Estado del servicio local

```bash
systemctl --user status autoguardado-wps-repair.service
curl -s http://127.0.0.1:18765/health
```

## Desinstalación

```bash
systemctl --user disable --now autoguardado-wps-repair.service 2>/dev/null || true
rm -f ~/.config/systemd/user/autoguardado-wps-repair.service
systemctl --user daemon-reload 2>/dev/null || true
rm -rf ~/.local/share/Kingsoft/wps/jsaddons/AutoGuardadoWPS*
```
O desde el repositorio local:
```bash
bash instalar.sh --uninstall
```

## Estructura

```text
AutoGuardadoWPS/
├── addon/
│   ├── images/
│   │   ├── repair.svg
│   │   ├── save.svg
│   │   └── settings.svg
│   ├── js/
│   │   └── main.js
│   ├── ui/
│   │   └── config.html
│   ├── index.html
│   ├── manifest.xml
│   └── ribbon.xml
├── service/
│   └── xlsx_repair_service.py
├── instalar.sh
└── README.md
```
