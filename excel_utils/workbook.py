import os
import re
import zipfile
import tempfile
import xml.etree.ElementTree as ET
from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula


def find_excel_file(upload_path):
    if not upload_path:
        return None
    if os.path.isfile(upload_path):
        return os.path.basename(upload_path)
    if not os.path.isdir(upload_path):
        return None

    candidates = []
    for filename in os.listdir(upload_path):
        lower_name = filename.lower()
        if not lower_name.endswith('.xlsx'):
            continue
        if filename.startswith(('.', '~$')) or filename.startswith('.~'):
            continue
        filepath = os.path.join(upload_path, filename)
        if os.path.isfile(filepath) and zipfile.is_zipfile(filepath):
            candidates.append(filename)

    if candidates:
        candidates.sort(key=lambda name: os.path.getmtime(os.path.join(upload_path, name)), reverse=True)
        return candidates[0]
    return None


def is_valid_excel_filename(filename):
    lower_name = filename.lower()
    if not lower_name.endswith('.xlsx'):
        return False
    if filename.startswith(('.', '~$')) or filename.startswith('.~'):
        return False
    if '..' in filename or '/' in filename or '\\' in filename:
        return False
    return True


def is_openpyxl_stylesheet_error(exc):
    message = str(exc)
    return (
        'openpyxl.styles.fills.Fill' in message
        or 'Fill() takes no arguments' in message
        or ('expected <class' in message and 'openpyxl.styles' in message)
        or isinstance(exc, IndexError) and message == 'list index out of range'
    )


def create_excel_copy_without_styles(filepath):
    temp_file = tempfile.NamedTemporaryFile(prefix='xlsx_no_styles_', suffix='.xlsx', delete=False)
    temp_path = temp_file.name
    temp_file.close()
    try:
        with zipfile.ZipFile(filepath, 'r') as src_zip, zipfile.ZipFile(temp_path, 'w', zipfile.ZIP_STORED) as dst_zip:
            for item in src_zip.infolist():
                if item.filename == 'xl/styles.xml':
                    continue
                data = src_zip.read(item.filename)
                if item.filename.startswith('xl/worksheets/') and item.filename.endswith('.xml'):
                    data = re.sub(br'\s+s="\d+"', b'', data)
                    data = re.sub(br'\s+style="\d+"', b'', data)
                    data = re.sub(br'\s+customFormat="1"', b'', data)
                dst_zip.writestr(item, data)
        return temp_path
    except Exception:
        try:
            os.remove(temp_path)
        except OSError:
            pass
        raise


def validate_workbook_readable(wb):
    for ws in wb.worksheets:
        _ = ws.max_row
        _ = ws.max_column


def load_workbook_with_style_fallback(filepath, data_only=False, read_only=False, keep_links=True):
    wb = None
    try:
        wb = load_workbook(filepath, data_only=data_only, read_only=read_only, keep_links=keep_links)
        validate_workbook_readable(wb)
        return wb, False
    except Exception as exc:
        close_workbook_safely(wb)
        if not is_openpyxl_stylesheet_error(exc):
            raise
        repaired_path = create_excel_copy_without_styles(filepath)
        try:
            wb = load_workbook(repaired_path, data_only=data_only, read_only=read_only, keep_links=keep_links)
            validate_workbook_readable(wb)
            setattr(wb, '_temporary_repaired_path', repaired_path)
            return wb, True
        except Exception:
            try:
                os.remove(repaired_path)
            except OSError:
                pass
            raise


def close_workbook_safely(wb):
    if not wb:
        return
    repaired_path = getattr(wb, '_temporary_repaired_path', None)
    try:
        wb.close()
    finally:
        if repaired_path:
            try:
                os.remove(repaired_path)
            except OSError:
                pass


def read_xlsx_sheet_names_from_archive(filepath):
    try:
        with zipfile.ZipFile(filepath, 'r') as archive:
            workbook_xml = archive.read('xl/workbook.xml')
    except Exception:
        return []

    try:
        root = ET.fromstring(workbook_xml)
    except ET.ParseError:
        return []

    ns = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    names = []
    for sheet in root.findall('.//main:sheet', ns):
        name = sheet.attrib.get('name')
        if name:
            names.append(name)
    return names


def get_display_cell_value(src_cell, value_cell):
    if src_cell.data_type == 'f' or is_formula_value(src_cell.value):
        return value_cell.value
    return src_cell.value


def is_formula_value(value):
    """统一识别公式值：数组/数据表公式对象，或以 = 开头的字符串公式。"""
    return isinstance(value, (ArrayFormula, DataTableFormula)) or (
        isinstance(value, str) and value.startswith('=')
    )


def sanitize_filename(name):
    return re.sub(r'[\\/:*?"<>|]', '_', str(name))


def sanitize_sheet_title(name):
    title = re.sub(r'[:\\/?*\[\]]', '_', str(name)).strip()
    return (title or 'Sheet')[:31]