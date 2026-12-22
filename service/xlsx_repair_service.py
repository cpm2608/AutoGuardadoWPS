#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Servicio local (127.0.0.1) y CLI para reparar archivos .xlsx/.xlsm
guardados por WPS Office / LibreOffice y asegurar compatibilidad con Excel 365.

Basado en reparar_archivo_xlsx_para_excel365() de ExcelTotal.py.
"""
from http.server import BaseHTTPRequestHandler, HTTPServer
import json
import os
import re
import sys
import time
import zipfile

HOST = "127.0.0.1"
PORT = 18765
MAX_BODY_BYTES = 16 * 1024

g_powerquery_cache = {}


def col_to_letter(col_idx):
    res = ""
    col_idx += 1
    while col_idx > 0:
        col_idx, rem = divmod(col_idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def letter_to_col(let):
    let = let.upper().replace("$", "")
    num = 0
    for c in let:
        if "A" <= c <= "Z":
            num = num * 26 + (ord(c) - ord("A") + 1)
    return max(0, num - 1)


def detectar_partes_powerquery(zip_path):
    """Detecta y extrae partes de Power Query / Data Model / M Mashup."""
    if not zip_path or not os.path.exists(zip_path):
        return {}
    pq_parts = {}
    try:
        with zipfile.ZipFile(zip_path, "r") as z:
            names = z.namelist()
            for name in names:
                lower_name = name.lower()
                if (
                    lower_name.startswith("customxml/")
                    or "connections.xml" in lower_name
                    or "querytable" in lower_name
                    or lower_name.startswith("xl/model/")
                ):
                    pq_parts[name] = z.read(name)
            if pq_parts:
                for rel_name in ("_rels/.rels", "xl/_rels/workbook.xml.rels", "[Content_Types].xml"):
                    if rel_name in names:
                        pq_parts["__orig__" + rel_name] = z.read(rel_name)
    except Exception:
        pass
    return pq_parts


def registrar_backup_powerquery(file_path):
    """Almacena en memoria un snapshot limpio de las partes Power Query."""
    if file_path and os.path.exists(file_path):
        if file_path not in g_powerquery_cache:
            parts = detectar_partes_powerquery(file_path)
            if parts:
                g_powerquery_cache[file_path] = parts
                return True
    return False


def merge_relationships(curr_bytes, orig_bytes, target_keywords=None):
    """Reintegra relaciones XML de Power Query omitidas."""
    if target_keywords is None:
        target_keywords = ["customxml", "connections", "querytable", "model"]
    curr_str = curr_bytes.decode("utf-8", errors="ignore")
    orig_str = orig_bytes.decode("utf-8", errors="ignore")
    orig_rel_tags = re.findall(r"<Relationship\b[^>]*/>", orig_str)
    modified = False
    existing_ids = set(re.findall(r'Id="([^"]+)"', curr_str))

    for tag in orig_rel_tags:
        if any(kw in tag.lower() for kw in target_keywords):
            m_target = re.search(r'Target="([^"]+)"', tag)
            if m_target:
                target_val = m_target.group(1)
                if target_val not in curr_str:
                    m_id = re.search(r'Id="([^"]+)"', tag)
                    new_tag = tag
                    if m_id and m_id.group(1) in existing_ids:
                        base_id = m_id.group(1)
                        idx = 1
                        while f"{base_id}_pq{idx}" in existing_ids:
                            idx += 1
                        new_id = f"{base_id}_pq{idx}"
                        new_tag = re.sub(r'Id="[^"]+"', f'Id="{new_id}"', new_tag)
                        existing_ids.add(new_id)
                    elif m_id:
                        existing_ids.add(m_id.group(1))
                    curr_str = re.sub(r"</Relationships>", f"  {new_tag}\n</Relationships>", curr_str)
                    modified = True
    return curr_str.encode("utf-8") if modified else curr_bytes


def merge_content_types(curr_bytes, orig_bytes, restored_parts):
    """Reintegra declaraciones de [Content_Types].xml para partes restauradas."""
    curr_str = curr_bytes.decode("utf-8", errors="ignore")
    orig_str = orig_bytes.decode("utf-8", errors="ignore")
    orig_overrides = re.findall(r"<Override\b[^>]*/>", orig_str)
    modified = False

    for tag in orig_overrides:
        m_part = re.search(r'PartName="([^"]+)"', tag)
        if m_part:
            part_name = m_part.group(1).lstrip("/")
            if part_name in restored_parts and part_name not in curr_str:
                curr_str = re.sub(r"</Types>", f"  {tag}\n</Types>", curr_str)
                modified = True

    if any("customxml" in p.lower() for p in restored_parts):
        if 'Extension="xml"' not in curr_str:
            default_xml = '<Default Extension="xml" ContentType="application/xml"/>'
            curr_str = re.sub(r"<Types\b[^>]*>", r"\g<0>\n  " + default_xml, curr_str)
            modified = True

    return curr_str.encode("utf-8") if modified else curr_bytes


def _is_valid_target(file_path):
    if not file_path or not isinstance(file_path, str):
        return False
    if not os.path.isabs(file_path):
        return False
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in (".xlsx", ".xlsm"):
        return False
    return os.path.isfile(file_path)


def reparar_archivo_xlsx_para_excel365(file_path):
    """Corrige discrepancias OpenXML (.xlsx/.xlsm) y restaura Power Query para Excel 365."""
    if not _is_valid_target(file_path):
        return False

    if file_path not in g_powerquery_cache:
        registrar_backup_powerquery(file_path)

    pq_backup = g_powerquery_cache.get(file_path, {})
    temp_path = file_path + ".tmp_pq_fixed.xlsx"
    modified = False

    try:
        with zipfile.ZipFile(file_path, "r") as zin:
            existing_names = set(zin.namelist())
            restored_parts = {}
            if pq_backup:
                for p_name, p_data in pq_backup.items():
                    if not p_name.startswith("__orig__") and p_name not in existing_names:
                        restored_parts[p_name] = p_data

            # Mapear tablas dinámicas a sus hojas correspondientes
            pivot_to_sheet = {}
            for name in existing_names:
                if name.startswith("xl/worksheets/_rels/sheet") and name.endswith(".xml.rels"):
                    sheet_file = "xl/worksheets/" + os.path.basename(name)[:-5]
                    try:
                        rel_txt = zin.read(name).decode("utf-8")
                        for m_pt in re.finditer(r'Target="(?:\.\./pivotTables/|pivotTables/)(pivotTable\d+\.xml)"', rel_txt):
                            pivot_to_sheet["xl/pivotTables/" + m_pt.group(1)] = sheet_file
                    except Exception:
                        pass

            phantom_cols_by_sheet = {}
            pivot_patches = {}
            for name in existing_names:
                if name.startswith("xl/pivotTables/pivotTable") and name.endswith(".xml"):
                    try:
                        p_txt = zin.read(name).decode("utf-8")
                        p_orig = p_txt

                        # 1. Namespaces para extensiones de Excel 2010+
                        if "xmlns:x14=" not in p_txt:
                            p_txt = re.sub(
                                r"<pivotTableDefinition\b",
                                '<pivotTableDefinition xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"',
                                p_txt,
                                count=1,
                            )
                        elif "mc:Ignorable=" not in p_txt:
                            p_txt = re.sub(
                                r"<pivotTableDefinition\b",
                                '<pivotTableDefinition mc:Ignorable="x14"',
                                p_txt,
                                count=1,
                            )

                        # 2. Inyectar fillDownLabels="1" para repetición de etiquetas de fila
                        def _inject_fill_down(m_field):
                            f_xml = m_field.group(0)
                            if 'fillDownLabels="1"' in f_xml:
                                return f_xml
                            ext_inner = (
                                '<ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}" '
                                'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
                                '<x14:pivotField fillDownLabels="1"/></ext>'
                            )
                            if "<extLst>" in f_xml:
                                f_xml = f_xml.replace("</extLst>", ext_inner + "</extLst>")
                            elif f_xml.endswith("/>"):
                                f_xml = f_xml[:-2] + f"><extLst>{ext_inner}</extLst></pivotField>"
                            else:
                                f_xml = re.sub(r"</pivotField>$", f"<extLst>{ext_inner}</extLst></pivotField>", f_xml)
                            return f_xml

                        p_txt = re.sub(
                            r'<pivotField\b[^>]*axis="axisRow"[^>]*?(?:/>|>.*?</pivotField>)',
                            _inject_fill_down,
                            p_txt,
                            flags=re.DOTALL,
                        )

                        # 3. Recortar columna vacía cuando no hay campos de datos
                        has_data_fields = (
                            "<dataFields" in p_txt
                            and not re.search(r'<dataFields\s+count="0"\s*/>', p_txt)
                        )
                        if not has_data_fields:
                            m_row_fields = re.findall(r"<rowFields\b[^>]*>(.*?)</rowFields>", p_txt, flags=re.DOTALL)
                            num_row_fields = len(re.findall(r"<field\b", m_row_fields[0])) if m_row_fields else 0
                            if num_row_fields > 0:
                                m_loc = re.search(r'<location\b([^>]*?)ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"([^>]*?)>', p_txt)
                                if m_loc:
                                    _, sc, sr, ec, er, _ = m_loc.groups()
                                    sc_idx = letter_to_col(sc)
                                    ec_idx = letter_to_col(ec)
                                    if (ec_idx - sc_idx + 1) > num_row_fields:
                                        correct_ec_idx = sc_idx + num_row_fields - 1
                                        correct_ec = col_to_letter(correct_ec_idx)
                                        target_sheet = pivot_to_sheet.get(name)
                                        if target_sheet:
                                            phantom_cols_by_sheet.setdefault(target_sheet, []).append(
                                                {
                                                    "cols": [
                                                        (col_to_letter(c), c + 1)
                                                        for c in range(correct_ec_idx + 1, ec_idx + 1)
                                                    ],
                                                    "sr": int(sr),
                                                    "er": int(er),
                                                }
                                            )
                                        p_txt = p_txt.replace(f'ref="{sc}{sr}:{ec}{er}"', f'ref="{sc}{sr}:{correct_ec}{er}"')

                        p_txt = re.sub(r'<colFields\b[^>]*>\s*<field\s+x="-2"\s*/>\s*</colFields>', "", p_txt)

                        if p_txt != p_orig:
                            pivot_patches[name] = p_txt.encode("utf-8")
                    except Exception:
                        pass

            with zipfile.ZipFile(temp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)

                    # 1. Tablas xl/tables/table*.xml
                    if item.filename.startswith("xl/tables/table") and item.filename.endswith(".xml"):
                        txt = data.decode("utf-8")
                        orig = txt
                        m_table = re.search(r'<table[^>]+ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"[^>]*totalsRowCount="1"', txt)
                        if not m_table:
                            m_table = re.search(r'<table[^>]*totalsRowCount="1"[^>]+ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"', txt)
                        if m_table:
                            sc, sr, ec, er = m_table.groups()
                            data_er = str(int(er) - 1)
                            txt = re.sub(r'<autoFilter\s+ref="[^"]+"', f'<autoFilter ref="{sc}{sr}:{ec}{data_er}"', txt)
                            r_ini = str(int(sr) + 1)
                            r_fin = str(int(er) - 1)
                            txt = re.sub(
                                r"SUBTOTAL\(109,([A-Z]+)\d+:([A-Z]+)\d+\)",
                                rf"SUBTOTAL(109,\g<1>{r_ini}:\g<2>{r_fin})",
                                txt,
                            )
                        if txt != orig:
                            data = txt.encode("utf-8")
                            modified = True

                    # 2. Hojas xl/worksheets/sheet*.xml
                    elif item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                        txt = data.decode("utf-8")
                        orig = txt

                        if item.filename in phantom_cols_by_sheet:
                            for ph_info in phantom_cols_by_sheet[item.filename]:
                                sr_num = ph_info["sr"]
                                er_num = ph_info["er"]
                                for col_str, col_num in ph_info["cols"]:
                                    def _remove_phantom_cell(m_c, _sr=sr_num, _er=er_num):
                                        c_tag = m_c.group(0)
                                        m_row = re.search(r'r="[A-Z]+(\d+)"', c_tag)
                                        if m_row and _sr <= int(m_row.group(1)) <= _er:
                                            return ""
                                        return c_tag

                                    txt = re.sub(
                                        rf'<c\s+r="{col_str}\d+"[^>]*>(?:.*?</c>|/>)',
                                        _remove_phantom_cell,
                                        txt,
                                        flags=re.DOTALL,
                                    )
                                    txt = re.sub(
                                        rf'<col\b([^>]*?)\bmin="{col_num}"\s+max="{col_num}"([^>]*?)\bhidden="(?:true|1)"([^>]*?)/>',
                                        rf'<col\g<1>min="{col_num}" max="{col_num}"\g<2>\g<3>/>',
                                        txt,
                                    )

                        def _remove_bad_dv(m_dvs):
                            dvs_content = m_dvs.group(0)
                            dv_nodes = re.findall(
                                r"<dataValidation\b[^>]*>(?:.*?</dataValidation>|/>)",
                                dvs_content,
                                flags=re.DOTALL,
                            )
                            clean_nodes = []
                            for node in dv_nodes:
                                if any(kw in node for kw in ("más funciones", "desvest", "formula2", "recuento", "promedio")):
                                    continue
                                clean_nodes.append(node)
                            if not clean_nodes:
                                return ""
                            return f'<dataValidations count="{len(clean_nodes)}">{" ".join(clean_nodes)}</dataValidations>'

                        txt = re.sub(
                            r"<dataValidations\b[^>]*>.*?</dataValidations>",
                            _remove_bad_dv,
                            txt,
                            flags=re.DOTALL,
                        )
                        txt = re.sub(
                            r"<f([^>]*)>SUBTOTAL\(109,([A-Z]+)3:([A-Z]+)12\)</f>",
                            r"<f\g<1>>SUBTOTAL(109,\g<2>4:\g<3>13)</f>",
                            txt,
                        )

                        if txt != orig:
                            data = txt.encode("utf-8")
                            modified = True

                    # 3. Relaciones _rels/.rels
                    elif item.filename == "_rels/.rels" and pq_backup and "__orig___rels/.rels" in pq_backup:
                        new_rel = merge_relationships(data, pq_backup["__orig___rels/.rels"])
                        if new_rel != data:
                            data = new_rel
                            modified = True

                    # 4. Relaciones xl/_rels/workbook.xml.rels
                    elif (
                        item.filename == "xl/_rels/workbook.xml.rels"
                        and pq_backup
                        and "__orig__xl/_rels/workbook.xml.rels" in pq_backup
                    ):
                        new_rel = merge_relationships(data, pq_backup["__orig__xl/_rels/workbook.xml.rels"])
                        if new_rel != data:
                            data = new_rel
                            modified = True

                    # 5. [Content_Types].xml
                    elif (
                        item.filename == "[Content_Types].xml"
                        and pq_backup
                        and "__orig__[Content_Types].xml" in pq_backup
                    ):
                        new_ct = merge_content_types(data, pq_backup["__orig__[Content_Types].xml"], list(restored_parts.keys()))
                        if new_ct != data:
                            data = new_ct
                            modified = True

                    # 6. Tablas dinámicas
                    elif item.filename in pivot_patches:
                        data = pivot_patches[item.filename]
                        modified = True

                    zout.writestr(item, data)

                for p_name, p_data in restored_parts.items():
                    zout.writestr(p_name, p_data)
                    modified = True

        if modified:
            for _ in range(25):
                try:
                    os.replace(temp_path, file_path)
                    return True
                except Exception:
                    time.sleep(0.1)
            return False
        else:
            if os.path.exists(temp_path):
                try:
                    os.remove(temp_path)
                except Exception:
                    pass
            return False
    except Exception:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except Exception:
                pass
        return False


class RepairHandler(BaseHTTPRequestHandler):
    def _send_json(self, code, payload):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        self._send_json(204, {})

    def do_GET(self):
        if self.path == "/health":
            self._send_json(200, {"ok": True, "service": "AutoGuardadoWPS-XLSX-Repair", "version": "1.1.0"})
        else:
            self._send_json(404, {"ok": False, "error": "not_found"})

    def do_POST(self):
        if self.path not in ("/backup", "/repair"):
            self._send_json(404, {"ok": False, "error": "not_found"})
            return
        try:
            length = int(self.headers.get("Content-Length", "0"))
            if length < 0 or length > MAX_BODY_BYTES:
                self._send_json(400, {"ok": False, "error": "invalid_length"})
                return
            raw = self.rfile.read(length)
            payload = json.loads(raw.decode("utf-8")) if raw else {}
            file_path = payload.get("path", "")
            if not _is_valid_target(file_path):
                self._send_json(400, {"ok": False, "error": "invalid_path"})
                return
            if self.path == "/backup":
                saved = registrar_backup_powerquery(file_path)
                self._send_json(200, {"ok": True, "backed_up": saved})
            else:
                repaired = reparar_archivo_xlsx_para_excel365(file_path)
                self._send_json(200, {"ok": True, "repaired": repaired})
        except Exception as e:
            self._send_json(500, {"ok": False, "error": str(e)})

    def log_message(self, format, *args):
        return


def main():
    if len(sys.argv) >= 2 and sys.argv[1] != "--serve":
        target = sys.argv[1]
        if not _is_valid_target(target):
            print(f"Error: ruta no válida o no es .xlsx/.xlsm: {target}", file=sys.stderr)
            sys.exit(1)
        changed = reparar_archivo_xlsx_para_excel365(target)
        print("Reparado:" if changed else "Sin cambios necesarios:", target)
        return

    server = HTTPServer((HOST, PORT), RepairHandler)
    print(f"AutoGuardadoWPS repair service escuchando en http://{HOST}:{PORT}", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
