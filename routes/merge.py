from flask import Blueprint
from core import *

bp = Blueprint('merge', __name__)

@bp.route('/merge/select-folder', methods=['POST'])
def select_merge_folder():
    def has_display_environment():
        if os.environ.get('DISPLAY'):
            return True
        if os.environ.get('WAYLAND_DISPLAY'):
            return True
        if os.environ.get('XDG_RUNTIME_DIR'):
            return True
        current_system = platform.system().lower()
        if current_system == 'darwin':
            try:
                result = subprocess.run(
                    ['pgrep', '-x', 'Finder'],
                    capture_output=True,
                    timeout=5
                )
                return result.returncode == 0
            except Exception:
                return True
        elif current_system == 'windows':
            try:
                result = subprocess.run(
                    ['tasklist', '/FI', 'IMAGENAME eq explorer.exe', '/NH'],
                    capture_output=True,
                    text=True,
                    timeout=5
                )
                return 'explorer.exe' in result.stdout
            except Exception:
                return True
        return False

    def choose_source_with_osascript():
        import subprocess
        script = '''
set userChoice to button returned of (display dialog "请选择要合并的来源" buttons {"取消", "选择ZIP", "选择文件夹"} default button "选择文件夹" cancel button "取消")
if userChoice is "选择文件夹" then
    return POSIX path of (choose folder with prompt "请选择要合并的 Excel 文件夹")
else if userChoice is "选择ZIP" then
    return POSIX path of (choose file of type {"zip"} with prompt "请选择要合并的 ZIP 压缩包")
end if
'''
        result = subprocess.run(
            ['osascript', '-e', script],
            capture_output=True,
            text=True,
            timeout=120
        )
        if result.returncode != 0:
            if result.stderr and '-128' not in result.stderr:
                raise RuntimeError(result.stderr.strip())
            return ''
        return result.stdout.strip()

    def choose_source_with_tkinter():
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        try:
            root.attributes('-topmost', True)
        except tk.TclError:
            pass
        root.update()
        try:
            selected_file = filedialog.askopenfilename(
                title='请选择 ZIP 压缩包，或取消后选择文件夹',
                filetypes=[('ZIP 压缩包', '*.zip'), ('所有文件', '*.*')]
            ).strip()
            if selected_file:
                return selected_file
            return filedialog.askdirectory(title='请选择要合并的 Excel 文件夹', mustexist=True).strip()
        finally:
            root.destroy()

    try:
        import platform

        if not has_display_environment():
            return jsonify({
                'error': '当前环境不支持图形界面文件选择',
                'message': '请手动输入文件夹或 ZIP 路径。此功能仅在本地桌面环境中可用。'
            }), 400

        errors = []
        source_path = ''
        current_system = platform.system().lower()
        if current_system == 'darwin':
            try:
                source_path = choose_source_with_osascript()
            except Exception as exc:
                errors.append(f'macOS 选择窗口打开失败：{exc}')
        else:
            try:
                source_path = choose_source_with_tkinter()
            except Exception as exc:
                errors.append(f'通用选择窗口打开失败：{exc}')

        if not source_path:
            if errors:
                return jsonify({'error': '无法打开选择窗口，请手动粘贴文件夹或 ZIP 路径。'}), 500
            return jsonify({'error': '已取消选择'}), 400

        if not source_path or (not os.path.isdir(source_path) and not is_zip_merge_source(source_path)):
            return jsonify({'error': '未选择有效文件夹或 ZIP 压缩包'}), 400
        return jsonify({'folder_path': source_path})
    except Exception as exc:
        return jsonify({'error': f'无法打开选择窗口：{exc}'}), 500



@bp.route('/merge/scan-folder', methods=['POST'])
def scan_merge_folder():
    data = request.get_json() or {}
    source_path = os.path.abspath(os.path.expanduser((data.get('folder_path') or '').strip()))
    temp_source = None
    try:
        folder_path, temp_source, source_type = prepare_merge_source(source_path)
        files = list_excel_files_in_folder(folder_path)
        if not files:
            source_label = 'ZIP 压缩包' if source_type == 'zip' else '文件夹'
            return jsonify({'error': f'{source_label}内没有可用的 .xlsx 文件'}), 400

        return jsonify({
            'folder_path': source_path,
            'source_type': source_type,
            'source_name': get_merge_source_name(source_path),
            'files': [
                {
                    'filename': item['filename'],
                    'size': item['size'],
                    'updated_at': item['updated_at']
                }
                for item in files
            ]
        })
    except ValueError as exc:
        return jsonify({'error': str(exc)}), 400
    finally:
        cleanup_merge_source(temp_source)



def analyze_single_file(file_info):
    wb = None
    wb_values = None
    result = {
        'sheet_names': [],
        'sheet_headers': {},
        'sheet_columns': {},
        'warnings': []
    }
    try:
        wb, repaired_styles = load_workbook_with_style_fallback(file_info['path'], data_only=False, read_only=True, keep_links=False)
        wb_values, repaired_value_styles = load_workbook_with_style_fallback(file_info['path'], data_only=True, read_only=True, keep_links=False)
        if repaired_styles or repaired_value_styles:
            result['warnings'].append({
                'filename': file_info['filename'],
                'warning': '文件样式表不兼容，已临时去除样式后读取 Sheet 和表头。'
            })
        for sheet_name in wb.sheetnames:
            result['sheet_names'].append(sheet_name)
            try:
                ws = wb[sheet_name]
                ws_values = wb_values[sheet_name]
                header_start_row, header_end_row = detect_merge_header_range(ws, ws_values)
                result['sheet_headers'][sheet_name] = {
                    'filename': file_info['filename'],
                    'header_start_row': header_start_row,
                    'header_end_row': header_end_row,
                    'header_rows': header_end_row
                }
                result['sheet_columns'][sheet_name] = get_merge_sort_columns(ws, ws_values, header_start_row, header_end_row)
            except Exception as sheet_error:
                result['sheet_headers'][sheet_name] = {
                    'filename': file_info['filename'],
                    'error': str(sheet_error)
                }
    except Exception as file_error:
        fallback_sheet_names = read_xlsx_sheet_names_from_archive(file_info['path'])
        for sheet_name in fallback_sheet_names:
            result['sheet_names'].append(sheet_name)
            result['sheet_headers'][sheet_name] = {
                'filename': file_info['filename'],
                'header_start_row': 1,
                'header_end_row': 1,
                'header_rows': 1,
                'warning': '仅读取到 Sheet 名，表头范围请手动确认。'
            }
        result['warnings'].append({
            'filename': file_info['filename'],
            'error': f'文件内容读取失败：{file_error}',
            'fallback_sheet_names': fallback_sheet_names
        })
    finally:
        close_workbook_safely(wb)
        close_workbook_safely(wb_values)
    return result


@bp.route('/merge/analyze-folder-sheets', methods=['POST'])
def analyze_merge_folder_sheets():
    data = request.get_json() or {}
    source_path = os.path.abspath(os.path.expanduser((data.get('folder_path') or '').strip()))
    temp_source = None
    try:
        folder_path, temp_source, source_type = prepare_merge_source(source_path)
        files = list_excel_files_in_folder(folder_path)
    except ValueError as exc:
        return jsonify({'error': str(exc)}), 400
    if not files:
        cleanup_merge_source(temp_source)
        return jsonify({'error': '没有可用的 .xlsx 文件'}), 400

    selected_filenames = [str(name) for name in (data.get('filenames') or []) if str(name).strip()]
    if selected_filenames:
        file_by_name = {item['filename']: item for item in files}
        files = [file_by_name[name] for name in selected_filenames if name in file_by_name]
    if not files:
        cleanup_merge_source(temp_source)
        return jsonify({'error': '请至少选择一个可分析的 .xlsx 文件'}), 400

    sheet_names = []
    sheet_headers = {}
    sheet_columns = {}
    analysis_warnings = []
    sheet_names_set = set()

    if len(files) > 1:
        import concurrent.futures
        max_workers = min(len(files), 4)
        with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = {executor.submit(analyze_single_file, file_info): file_info for file_info in files}
            for future in concurrent.futures.as_completed(futures):
                try:
                    result = future.result()
                    for sn in result['sheet_names']:
                        if sn not in sheet_names_set:
                            sheet_names.append(sn)
                            sheet_names_set.add(sn)
                    for sn, headers in result['sheet_headers'].items():
                        sheet_headers.setdefault(sn, []).append(headers)
                    for sn, columns in result['sheet_columns'].items():
                        if sn not in sheet_columns:
                            sheet_columns[sn] = columns
                    analysis_warnings.extend(result['warnings'])
                except Exception as exc:
                    analysis_warnings.append({
                        'filename': futures[future]['filename'],
                        'error': f'并行分析失败：{exc}'
                    })
    else:
        for file_info in files:
            result = analyze_single_file(file_info)
            for sn in result['sheet_names']:
                if sn not in sheet_names_set:
                    sheet_names.append(sn)
                    sheet_names_set.add(sn)
            for sn, headers in result['sheet_headers'].items():
                sheet_headers.setdefault(sn, []).append(headers)
            for sn, columns in result['sheet_columns'].items():
                if sn not in sheet_columns:
                    sheet_columns[sn] = columns
            analysis_warnings.extend(result['warnings'])

    cleanup_merge_source(temp_source)

    if not sheet_names:
        detail = '；'.join(
            f"{item.get('filename', '')}：{item.get('error') or item.get('warning', '')}"
            for item in analysis_warnings[:3]
        )
        message = '没有读取到 Sheet，请确认所选文件能在 Excel/WPS 中正常打开并另存为 .xlsx'
        if detail:
            message += f'。读取提示：{detail}'
        return jsonify({'error': message, 'warnings': analysis_warnings}), 400

    return jsonify({
        'folder_path': source_path,
        'source_type': source_type,
        'source_name': get_merge_source_name(source_path),
        'sheet_names': sheet_names,
        'sheet_headers': sheet_headers,
        'sheet_columns': sheet_columns,
        'file_count': len(files),
        'warnings': analysis_warnings
    })



@bp.route('/merge/sheet-columns', methods=['POST'])
def get_merge_sheet_columns_for_range():
    data = request.get_json() or {}
    source_path = os.path.abspath(os.path.expanduser((data.get('folder_path') or '').strip()))
    temp_source = None
    try:
        folder_path, temp_source, _ = prepare_merge_source(source_path)
        files = list_excel_files_in_folder(folder_path)
    except ValueError as exc:
        return jsonify({'error': str(exc)}), 400

    sheet_name = str(data.get('sheet_name') or '').strip()
    if not sheet_name:
        cleanup_merge_source(temp_source)
        return jsonify({'error': '缺少 Sheet 名'}), 400

    header_start_row = parse_merge_header_rows_override(data.get('header_start_row')) or 1
    header_end_row = parse_merge_header_rows_override(data.get('header_end_row')) or header_start_row
    if header_end_row < header_start_row:
        header_end_row = header_start_row

    selected_filenames = [str(name) for name in (data.get('filenames') or []) if str(name).strip()]
    if selected_filenames:
        file_by_name = {item['filename']: item for item in files}
        files = [file_by_name[name] for name in selected_filenames if name in file_by_name]
    if not files:
        cleanup_merge_source(temp_source)
        return jsonify({'error': '请至少选择一个可读取的 .xlsx 文件'}), 400

    read_errors = []
    for file_info in files:
        wb = None
        wb_values = None
        try:
            wb, _ = load_workbook_with_style_fallback(file_info['path'], data_only=False, read_only=True, keep_links=False)
            wb_values, _ = load_workbook_with_style_fallback(file_info['path'], data_only=True, read_only=True, keep_links=False)
            ws = get_merge_sheet(wb, sheet_name)
            ws_values = get_merge_sheet(wb_values, sheet_name)
            if ws is None or ws_values is None:
                continue
            start = min(max(header_start_row, 1), ws.max_row)
            end = min(max(header_end_row, start), ws.max_row)
            response = jsonify({
                'sheet_name': sheet_name,
                'filename': file_info['filename'],
                'header_start_row': start,
                'header_end_row': end,
                'columns': get_merge_sort_columns(ws, ws_values, start, end)
            })
            cleanup_merge_source(temp_source)
            return response
        except Exception as exc:
            read_errors.append(f"{file_info['filename']}：{exc}")
        finally:
            close_workbook_safely(wb)
            close_workbook_safely(wb_values)

    cleanup_merge_source(temp_source)
    if read_errors:
        return jsonify({'error': f'没有成功读取到 Sheet「{sheet_name}」的排序列。读取提示：' + '；'.join(read_errors[:3])}), 400
    return jsonify({'error': f'所选文件中找不到 Sheet：{sheet_name}'}), 400



@bp.route('/merge/folder', methods=['POST'])
def merge_folder_files():
    try:
        return jsonify(build_merge_folder_result(request.get_json() or {}))
    except ValueError as exc:
        return jsonify({'error': str(exc)}), 400



@bp.route('/merge/start', methods=['POST'])
def start_merge_folder_files():
    job_id = uuid.uuid4().hex
    payload = request.get_json() or {}
    with MERGE_JOBS_LOCK:
        MERGE_JOBS[job_id] = {
            'status': 'queued',
            'stage': '等待开始合并',
            'processed': 0,
            'total': 0,
            'percent': 0,
            'created_at': datetime.now().strftime('%H:%M:%S')
        }

    log_event('创建多表合并任务', job_id=job_id, folder_path=payload.get('folder_path'), file_count=len(payload.get('filenames') or []))
    worker = threading.Thread(target=run_merge_job, args=(job_id, payload), daemon=True)
    worker.start()
    return jsonify({'job_id': job_id})



@bp.route('/merge/progress/<job_id>')
def merge_progress(job_id):
    with MERGE_JOBS_LOCK:
        job = MERGE_JOBS.get(job_id)
        if not job:
            return jsonify({'error': '找不到合并任务'}), 404
        return jsonify(dict(job))



@bp.route('/merge/cancel/<job_id>', methods=['POST'])
def cancel_merge_job(job_id):
    with MERGE_JOBS_LOCK:
        job = MERGE_JOBS.get(job_id)
        if not job:
            return jsonify({'error': '找不到合并任务'}), 404
        if job.get('status') in ('done', 'error', 'cancelled'):
            return jsonify({'status': job.get('status'), 'stage': job.get('stage', '')})
        job['cancel_requested'] = True
        job['stage'] = '正在停止合并...'
        job['updated_at'] = datetime.now().strftime('%H:%M:%S')
    return jsonify({'status': 'cancelling', 'stage': '正在停止合并...'})
