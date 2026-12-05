"""Ghi giá trị vào một vùng ô của file .xlsx bằng cách sửa thẳng XML bên trong file.

Dùng khi Excel API (Graph) từ chối sửa file vì file có form controls / ActiveX
(lỗi UnsupportedFeatureEditWarning). Chỉ sheet đích và workbook.xml bị sửa;
mọi phần khác (control, macro, link ngoài, định dạng, ảnh...) được chép nguyên byte.
Không dùng openpyxl vì openpyxl làm mất control và link ngoài.
"""
import io
import re
import zipfile
import datetime
import posixpath
from lxml import etree

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
CALC_CHAIN_TYPE = NS_REL + "/calcChain"

M = "{%s}" % NS_MAIN
_DATETIME_STR = re.compile(r"^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}(\.\d+)?$")
_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _col_letter(n):
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _split_ref(ref):
    m = re.match(r"([A-Z]+)(\d+)$", ref)
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return col, int(m.group(2))


def _excel_serial(dt):
    delta = dt - datetime.datetime(1899, 12, 30)
    return delta.days + delta.seconds / 86400 + delta.microseconds / 86400e6


def _fmt_number(v):
    if isinstance(v, int):
        return str(v)
    return repr(float(v))


def _set_cell_value(c, value):
    """Thay nội dung ô c bằng value, giữ nguyên định dạng (thuộc tính s)."""
    for child in list(c):
        if child.tag == M + "f" and child.get("t") in ("shared", "array") and child.get("ref"):
            raise Exception(
                f"Ô {c.get('r')} là gốc của công thức {child.get('t')} ({child.get('ref')}); "
                "ghi đè sẽ làm hỏng file. Hãy bỏ công thức này khỏi vùng dán."
            )
        c.remove(child)
    c.attrib.pop("t", None)
    c.attrib.pop("cm", None)
    c.attrib.pop("vm", None)

    if isinstance(value, str) and _DATETIME_STR.match(value):
        value = _excel_serial(datetime.datetime.fromisoformat(value))
    if isinstance(value, datetime.datetime):
        value = _excel_serial(value)
    elif isinstance(value, datetime.date):
        value = _excel_serial(datetime.datetime(value.year, value.month, value.day))

    if value is None or value == "":
        return
    if isinstance(value, bool):
        c.set("t", "b")
        etree.SubElement(c, M + "v").text = "1" if value else "0"
    elif isinstance(value, (int, float)):
        etree.SubElement(c, M + "v").text = _fmt_number(value)
    else:
        text = _ILLEGAL_XML.sub("", str(value))
        c.set("t", "inlineStr")
        is_ = etree.SubElement(c, M + "is")
        t = etree.SubElement(is_, M + "t")
        t.text = text
        if text != text.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def _write_block(sheet_xml, start_row, start_col, values):
    root = etree.fromstring(sheet_xml)
    sheet_data = root.find(M + "sheetData")
    rows = {int(r.get("r")): r for r in sheet_data.findall(M + "row")}

    for i, row_values in enumerate(values):
        rnum = start_row + i
        row = rows.get(rnum)
        if row is None:
            row = etree.Element(M + "row", r=str(rnum))
            later = [n for n in rows if n > rnum]
            if later:
                rows[min(later)].addprevious(row)
            else:
                sheet_data.append(row)
            rows[rnum] = row
        row.attrib.pop("spans", None)  # gợi ý tối ưu, Excel tự tính lại

        cells = {}
        for c in row.findall(M + "c"):
            ref = c.get("r")
            if ref is None:
                raise Exception(f"Dòng {rnum} có ô không ghi địa chỉ, không sửa an toàn được.")
            cells[_split_ref(ref)[0]] = c

        for j, value in enumerate(row_values):
            cnum = start_col + j
            c = cells.get(cnum)
            if c is None:
                if value is None or value == "":
                    continue
                c = etree.Element(M + "c", r=f"{_col_letter(cnum)}{rnum}")
                later = [n for n in cells if n > cnum]
                if later:
                    cells[min(later)].addprevious(c)
                else:
                    row.append(c)
                cells[cnum] = c
            _set_cell_value(c, value)

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _rels_path(part):
    d, f = posixpath.split(part)
    return posixpath.join(d, "_rels", f + ".rels")


def _resolve(base_part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


def write_range(xlsx_bytes, sheet_name, start_row, start_col, values):
    """Trả về bytes của file mới sau khi ghi values (list các dòng) từ ô (start_row, start_col)."""
    zin = zipfile.ZipFile(io.BytesIO(xlsx_bytes))
    names = zin.namelist()

    # Tìm part của workbook qua _rels/.rels
    root_rels = etree.fromstring(zin.read("_rels/.rels"))
    wb_part = next(
        _resolve("", r.get("Target")) for r in root_rels
        if r.get("Type", "").endswith("/officeDocument")
    )
    if not wb_part.endswith(".xml"):
        raise Exception(f"File không phải .xlsx dạng XML ({wb_part}); cách sửa trực tiếp chỉ dùng cho .xlsx/.xlsm.")
    wb_rels_part = _rels_path(wb_part)
    wb = etree.fromstring(zin.read(wb_part))
    wb_rels = etree.fromstring(zin.read(wb_rels_part))

    sheet = next((s for s in wb.iter(M + "sheet") if s.get("name") == sheet_name), None)
    if sheet is None:
        raise Exception(f"File không có sheet '{sheet_name}'")
    rid = sheet.get("{%s}id" % NS_REL)
    rel = next(r for r in wb_rels if r.get("Id") == rid)
    sheet_part = _resolve(wb_part, rel.get("Target"))

    replaced = {sheet_part: _write_block(zin.read(sheet_part), start_row, start_col, values)}

    # Bắt Excel tính lại toàn bộ khi mở, vì công thức ở sheet khác đang giữ giá trị cũ
    calc = wb.find(M + "calcPr")
    if calc is None:
        calc = etree.Element(M + "calcPr")
        anchor = None
        for tag in ("oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
                    "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"):
            anchor = wb.find(M + tag)
            if anchor is not None:
                break
        if anchor is not None:
            anchor.addprevious(calc)
        else:
            wb.append(calc)
    calc.set("fullCalcOnLoad", "1")
    replaced[wb_part] = etree.tostring(wb, xml_declaration=True, encoding="UTF-8", standalone=True)

    # Bỏ calcChain (Excel tự dựng lại) để tránh lỗi "file bị hỏng" khi ô công thức bị ghi đè
    dropped = set()
    for r in list(wb_rels):
        if r.get("Type") == CALC_CHAIN_TYPE:
            dropped.add(_resolve(wb_part, r.get("Target")))
            wb_rels.remove(r)
    if dropped:
        replaced[wb_rels_part] = etree.tostring(wb_rels, xml_declaration=True, encoding="UTF-8", standalone=True)
        ct = etree.fromstring(zin.read("[Content_Types].xml"))
        for o in list(ct):
            if o.get("PartName", "").lstrip("/") in dropped:
                ct.remove(o)
        replaced["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            if info.filename in dropped:
                continue
            data = replaced.get(info.filename)
            if data is None:
                zout.writestr(info, zin.read(info.filename))
            else:
                zout.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


# ---------------------------------------------------------------------------
# Gỡ form controls / ActiveX khỏi file .xlsx để Excel API (Graph) sửa được lại.
# ---------------------------------------------------------------------------
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
CTRL_REL_TYPES = (NS_REL + "/ctrlProp", NS_REL + "/control")
CTRL_PART_PREFIXES = ("xl/ctrlProps/", "xl/activeX/")


def _remove_with_wrapper(el):
    """Xoá el; nếu el nằm trong mc:AlternateContent thì xoá cả khối đó."""
    node = el
    while node.getparent() is not None and node.getparent().tag in (
            "{%s}Choice" % NS_MC, "{%s}Fallback" % NS_MC, "{%s}AlternateContent" % NS_MC):
        node = node.getparent()
    node.getparent().remove(node)


def _strip_vml(vml_bytes):
    """Bỏ các shape là control trong file VML (giữ lại ghi chú/comment). Trả về (bytes, còn shape không)."""
    root = etree.fromstring(vml_bytes)
    x = "urn:schemas-microsoft-com:office:excel"
    v = "urn:schemas-microsoft-com:vml"
    o = "urn:schemas-microsoft-com:office:office"
    removed = 0
    for shape in list(root.iter("{%s}shape" % v)):
        cd = shape.find("{%s}ClientData" % x)
        if cd is not None and cd.get("ObjectType") != "Note":
            shape.getparent().remove(shape)
            removed += 1
            continue
        # Ghi chú có ảnh làm nền: Excel Online coi như control và không cho sửa file.
        # Bỏ ảnh nền, giữ lại ghi chú (nền vàng mặc định).
        for fill in shape.findall("{%s}fill" % v):
            if fill.get("{%s}relid" % o) or fill.get("{%s}href" % o):
                ref = (shape.find("{%s}ClientData" % x).findtext("{%s}Row" % x, "?") if cd is not None else "?")
                for attr in ("{%s}relid" % o, "{%s}href" % o, "{%s}title" % o, "type", "size", "aspect",
                             "origin", "position", "recolor"):
                    fill.attrib.pop(attr, None)
                fill.set("color2", "#ffffe1")
                removed += 1
    left = len(list(root.iter("{%s}shape" % v)))
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8"), left, removed


def _strip_drawing(drawing_bytes):
    """Bỏ các anchor là control (shape có a14:compatExt) trong drawing. Trả về (bytes, số đã bỏ)."""
    root = etree.fromstring(drawing_bytes)
    removed = 0
    for ext in list(root.iter("{http://schemas.microsoft.com/office/drawing/2010/main}compatExt")):
        anchor = ext
        while anchor is not None and not etree.QName(anchor).localname.endswith("Anchor"):
            anchor = anchor.getparent()
        if anchor is not None and anchor.getparent() is not None:
            _remove_with_wrapper(anchor)
            removed += 1
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), removed


def strip_controls(xlsx_bytes):
    """Trả về (bytes mới, danh sách mô tả những gì đã gỡ). Không có control thì trả về bytes cũ."""
    zin = zipfile.ZipFile(io.BytesIO(xlsx_bytes))
    names = set(zin.namelist())
    replaced, dropped, report = {}, set(), []

    for part in sorted(n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n)):
        rels_part = _rels_path(part)
        if rels_part not in names:
            continue
        sheet = etree.fromstring(zin.read(part))
        rels = etree.fromstring(zin.read(rels_part))
        rel_by_id = {r.get("Id"): r for r in rels}
        changed = False

        n_ctrl = 0
        for ctrls in list(sheet.iter(M + "controls")):
            n_ctrl += len(list(ctrls.iter(M + "control")))
            _remove_with_wrapper(ctrls)
            changed = True
        for r in list(rels):
            if r.get("Type") in CTRL_REL_TYPES:
                dropped.add(_resolve(part, r.get("Target")))
                rels.remove(r)
                changed = True

        # Form control kiểu cũ nằm trong VML (legacyDrawing)
        for ld in list(sheet.iter(M + "legacyDrawing")):
            rid = ld.get("{%s}id" % NS_REL)
            r = rel_by_id.get(rid)
            if r is None:
                continue
            vml_part = _resolve(part, r.get("Target"))
            if vml_part not in names:
                continue
            vml, left, removed = _strip_vml(zin.read(vml_part))
            if removed:
                n_ctrl += removed
                if left:
                    replaced[vml_part] = vml
                    vml_rels = _rels_path(vml_part)
                    if vml_rels in names:
                        vr = etree.fromstring(zin.read(vml_rels))
                        vml_text = vml.decode("utf-8", "ignore")
                        for rr in list(vr):
                            if f'"{rr.get("Id")}"' not in vml_text:
                                vr.remove(rr)
                        replaced[vml_rels] = etree.tostring(vr, xml_declaration=True, encoding="UTF-8", standalone=True)
                else:
                    ld.getparent().remove(ld)
                    rels.remove(r)
                    dropped.add(vml_part)
                changed = True

        # Hình vẽ đại diện control trong drawing (Excel 2010+)
        for r in rels:
            if r.get("Type") == NS_REL + "/drawing":
                d_part = _resolve(part, r.get("Target"))
                if d_part in names:
                    data, removed = _strip_drawing(zin.read(d_part))
                    if removed:
                        replaced[d_part] = data
                        changed = True

        if changed:
            replaced[part] = etree.tostring(sheet, xml_declaration=True, encoding="UTF-8", standalone=True)
            replaced[rels_part] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)
            report.append(f"{part}: gỡ {n_ctrl} control")

    # Gỡ luôn các part control/ActiveX còn sót và rels của chúng
    for n in names:
        if n.startswith(CTRL_PART_PREFIXES):
            dropped.add(n)
    if not report and not dropped:
        return xlsx_bytes, []

    ct = etree.fromstring(zin.read("[Content_Types].xml"))
    for o in list(ct):
        if o.get("PartName", "").lstrip("/") in dropped:
            ct.remove(o)
    replaced["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            if info.filename in dropped or (info.filename.startswith(CTRL_PART_PREFIXES)):
                continue
            data = replaced.get(info.filename)
            if data is None:
                zout.writestr(info, zin.read(info.filename))
            else:
                zout.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)
    report.append(f"bỏ {len(dropped)} part control/ActiveX")
    return out.getvalue(), report
