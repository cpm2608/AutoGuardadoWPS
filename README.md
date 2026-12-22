# AutoGuardadoWPS (Linux)

Complemento **JS Add-in** offline para **WPS Office 12.x en Linux** que agrega una pestaña **Autoguardado** en **Writer** (`wps`), **Spreadsheets** (`et`) y **Presentation** (`wpp`) para guardar periódicamente los documentos locales modificados.

Está basado en la misma lógica de autoguardado local de un complemento VSTO de Microsoft Office (guardar cada `N` minutos solo archivos locales ya guardados una vez, con cambios pendientes y que no sean de solo lectura).

## Características

- Pestaña **Autoguardado** en la cinta de opciones con:
  - **Autoguardado** (botón de activación/desactivación rápida).
  - **Guardar ahora** (guarda de inmediato todos los documentos locales con cambios pendientes).
  - **Configurar** (activa/desactiva el temporizador, ajusta el intervalo entre `1` y `120` minutos y muestra la hora del último guardado).
- Funciona **100 % offline** en Linux (sin servidores externos ni `sudo`).
- Respeta otros complementos ya registrados en `~/.local/share/Kingsoft/wps/jsaddons/publish.xml`.
- Omite automáticamente documentos nuevos sin ruta, archivos de solo lectura y documentos en la nube (`http`/`https`).

## Instalación en un solo comando (no requiere `sudo`)

### Debian / Ubuntu
```bash
(sudo apt-get update -qq && sudo apt-get install -y curl tar python3 && TMP="$(mktemp -d)" && trap 'rm -rf "$TMP"' EXIT && curl -fsSL https://github.com/cpm2608/AutoGuardadoWPS/archive/refs/heads/main.tar.gz | tar -xz -C "$TMP" && bash "$TMP/AutoGuardadoWPS-main/instalar.sh")
```

### Red Hat / Fedora
```bash
(sudo dnf install -y curl tar python3 && TMP="$(mktemp -d)" && trap 'rm -rf "$TMP"' EXIT && curl -fsSL https://github.com/cpm2608/AutoGuardadoWPS/archive/refs/heads/main.tar.gz | tar -xz -C "$TMP" && bash "$TMP/AutoGuardadoWPS-main/instalar.sh")
```

> Si ya tienes `curl`, `tar` y `python3`, puedes omitir la parte de `apt-get`/`dnf` y no necesitarás `sudo` en absoluto.

## Desinstalación

```bash
rm -rf ~/.local/share/Kingsoft/wps/jsaddons/AutoGuardadoWPS_1.0.0
```
O si tienes el repositorio descargado localmente:
```bash
bash instalar.sh --uninstall
```

## Estructura

```text
AutoGuardadoWPS/
├── addon/
│   ├── images/
│   │   ├── save.svg
│   │   └── settings.svg
│   ├── js/
│   │   └── main.js
│   ├── ui/
│   │   └── config.html
│   ├── index.html
│   ├── manifest.xml
│   └── ribbon.xml
├── instalar.sh
└── README.md
```

## Notas

- Los ajustes se guardan en `Application.PluginStorage` con respaldo en `localStorage` (por defecto: **activo**, cada **5 minutos**).
- Tras instalar o desinstalar, cierra por completo WPS Office y sus procesos en segundo plano (`pkill -f /opt/kingsoft/wps-office/office6/`) antes de volver a abrirlo.
