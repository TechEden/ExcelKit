from flask import Blueprint
from core import *

bp = Blueprint('split', __name__)

@bp.route('/split', methods=['POST'])
def split_file():
    wb = None
    wb_values = None
    opened_workbooks = []
    try:
        data = request.json
        session_id = data.get('session_id')
        split_column = data.get('split_column')
        header_rows = data.get('header_rows', 1)
        group_values = data.get('group_values', [])
        file_suffix = data.get('file_suffix', '')
        output_base_dir = data.get('output_base_dir', '')
        output_path_mode = data.get('output_path_mode', 'by_file_time')
        category_archive_root_name = data.get('category_archive_root_name') or data.get('split_category_name') or '分类拆分'
        split_category_name = data.get('split_category_name') or f"第{split_column}列"
        sheet_name = data.get('sheet_name', None)
        keep_other_sheets = data.get('keep_other_sheets', False)
        keep_sheet_names = data.get('keep_sheet_names', [])
        limit_keep_sheets = data.get('limit_keep_sheets', False)
        preserve_formulas = data.get('preserve_formulas', False)
        requested_output_columns = data.get('output_columns', [])
        requested_formula_columns = data.get('formula_columns', [])

        if not session_id or not split_column:
            return jsonify({'error': '缺少必要参数'}), 400

        # Find upload path: search nested structure for session_id directory
        upload_path = find_upload_path(session_id)
        excel_file = find_excel_file(upload_path)

        if not upload_path or not excel_file:
            return jsonify({'error': '找不到Excel文件'}), 400

        filepath = resolve_upload_filepath(upload_path, excel_file)
        excel_base_name = os.path.splitext(excel_file)[0]

        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')

        wb, _ = load_workbook_with_style_fallback(filepath)
        ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
        target_sheet_title = ws.title
        sheet_base_name = sanitize_filename(target_sheet_title)
        default_folder = f"{sheet_base_name}_{timestamp}"
        common_output_path, time_folder, relative_output_folder = build_category_split_output_path(
            excel_base_name,
            default_folder,
            timestamp,
            output_base_dir,
            output_path_mode,
            split_category_name,
            category_archive_root_name
        )
        mode = normalize_split_output_path_mode(output_path_mode)
        archive_root = get_split_archive_root(output_base_dir, excel_base_name, category_archive_root_name) if mode == 'by_category_time' else None
        output_dir = archive_root if mode == 'by_category_time' else common_output_path
        if mode == 'by_file_time':
            os.makedirs(common_output_path, exist_ok=True)
            register_download_dir(common_output_path)
        elif archive_root:
            os.makedirs(archive_root, exist_ok=True)
            register_download_dir(archive_root)

        wb_values, _ = load_workbook_with_style_fallback(filepath, data_only=True)
        ws_group_values = wb_values[target_sheet_title] if target_sheet_title in wb_values.sheetnames else wb_values.active
        ws_values = ws
        if not preserve_formulas:
            ws_values = ws_group_values
        output_columns = normalize_output_columns(requested_output_columns, ws.max_column)
        formula_columns = normalize_formula_columns(requested_formula_columns, ws.max_column)

        groups = {}
        start_row = 1 + header_rows
        end_row = ws.max_row
        
        src_rows = ws.iter_rows(min_row=start_row, max_row=end_row, min_col=split_column, max_col=split_column, values_only=False)
        value_rows = ws_group_values.iter_rows(min_row=start_row, max_row=end_row, min_col=split_column, max_col=split_column, values_only=False)
        
        for row_idx, (src_cell, value_cell) in enumerate(zip(src_rows, value_rows), start_row):
            cell_value = get_display_cell_value(src_cell[0], value_cell[0])
            if cell_value is not None:
                key = str(cell_value)
                if key not in groups:
                    groups[key] = []
                groups[key].append(row_idx)

        if group_values:
            groups = {k: v for k, v in groups.items() if k in group_values}

        total_groups = len(groups)
        results = []
        for group_key, row_numbers in groups.items():

            if keep_other_sheets:
                new_wb, _ = load_workbook_with_style_fallback(filepath)
                opened_workbooks.append(new_wb)
                if target_sheet_title not in new_wb.sheetnames:
                    return jsonify({'error': f'找不到Sheet: {target_sheet_title}'}), 400
                selected_keep_sheets = normalize_sheet_names(keep_sheet_names, new_wb.sheetnames, excluded_sheet_names=[target_sheet_title])
                if limit_keep_sheets:
                    prune_workbook_sheets(new_wb, [target_sheet_title] + selected_keep_sheets)
                new_ws = new_wb[target_sheet_title]
                if new_ws.max_row:
                    new_ws.delete_rows(1, new_ws.max_row)
                if new_ws.max_column:
                    new_ws.delete_cols(1, new_ws.max_column)
            else:
                new_wb = Workbook()
                opened_workbooks.append(new_wb)
                new_ws = new_wb.active

            new_ws.title = sanitize_sheet_title(group_key)

            copy_selected_column_widths(ws, new_ws, output_columns)

            for src_row in range(1, header_rows + 1):
                copy_selected_columns_row(ws, ws_values, new_ws, src_row, src_row, output_columns, preserve_formulas, formula_columns)

            for idx, src_row in enumerate(row_numbers):
                dst_row = idx + header_rows + 1
                copy_selected_columns_row(ws, ws_values, new_ws, src_row, dst_row, output_columns, preserve_formulas, formula_columns)

            copy_selected_merged_cells(ws, new_ws, output_columns)

            for src_row in range(1, header_rows + 1):
                dst_row = src_row
                if ws.row_dimensions[src_row].height:
                    new_ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height

            for idx, src_row in enumerate(row_numbers):
                dst_row = idx + header_rows + 1
                if ws.row_dimensions[src_row].height:
                    new_ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height

            file_output_path = common_output_path
            if mode == 'by_category_time':
                file_output_path, _, _ = build_category_split_output_path(
                    excel_base_name,
                    default_folder,
                    timestamp,
                    output_base_dir,
                    output_path_mode,
                    split_category_name,
                    category_archive_root_name,
                    group_key
                )
                os.makedirs(file_output_path, exist_ok=True)
                register_download_dir(file_output_path)
            output_filename = build_split_result_filename(target_sheet_title, group_key, file_suffix)
            output_filepath = os.path.join(file_output_path, output_filename)
            mark_workbook_for_formula_recalculation(new_wb)
            new_wb.save(output_filepath)
            close_workbook_safely(new_wb)

            results.append({
                'filename': output_filename,
                'group_value': group_key,
                'row_count': len(row_numbers),
                'output_dir': file_output_path
            })

        result = jsonify({
            'results': results,
            'session_id': session_id,
            'total': total_groups,
            'processed': len(results),
            'output_folder': relative_output_folder or time_folder,
            'output_dir': output_dir
        })
        return result
    except Exception as e:
        import traceback
        print(f"Error in split_file: {str(e)}")
        print(traceback.format_exc())
        return jsonify({'error': str(e)}), 500
    finally:
        for wb_to_close in opened_workbooks:
            close_workbook_safely(wb_to_close)
        close_workbook_safely(wb)
        close_workbook_safely(wb_values)



@bp.route('/split/start', methods=['POST'])
def start_split_file():
    job_id = uuid.uuid4().hex
    payload = request.json or {}
    with SPLIT_JOBS_LOCK:
        SPLIT_JOBS[job_id] = {
            'status': 'queued',
            'stage': '等待开始',
            'processed': 0,
            'total': 0,
            'percent': 0,
            'created_at': datetime.now().strftime('%H:%M:%S')
        }

    log_event('创建按分类单 Sheet 拆分任务', job_id=job_id, session_id=payload.get('session_id'), sheet_name=payload.get('sheet_name'), split_column=payload.get('split_column'))
    worker = threading.Thread(target=run_split_job, args=(job_id, payload), daemon=True)
    worker.start()
    return jsonify({'job_id': job_id})



@bp.route('/split/cancel/<job_id>', methods=['POST'])
def cancel_split_job(job_id):
    with SPLIT_JOBS_LOCK:
        job = SPLIT_JOBS.get(job_id)
        if not job:
            return jsonify({'error': '找不到任务'}), 404
        if job.get('status') in ('done', 'error', 'cancelled'):
            return jsonify({'status': job.get('status'), 'stage': job.get('stage', '')})
        job['cancel_requested'] = True
        job['stage'] = '正在停止拆分...'
        job['updated_at'] = datetime.now().strftime('%H:%M:%S')
    return jsonify({'status': 'cancelling', 'stage': '正在停止拆分...'})



@bp.route('/split/progress/<job_id>')
def split_progress(job_id):
    with SPLIT_JOBS_LOCK:
        job = SPLIT_JOBS.get(job_id)
        if not job:
            return jsonify({'error': '找不到任务'}), 404
        return jsonify(dict(job))



@bp.route('/split_fixed_rows/start', methods=['POST'])
def start_fixed_rows_split():
    job_id = uuid.uuid4().hex
    payload = request.json or {}
    with SPLIT_JOBS_LOCK:
        SPLIT_JOBS[job_id] = {
            'status': 'queued',
            'stage': '等待开始固定行数拆分',
            'processed': 0,
            'total': 0,
            'percent': 0,
            'created_at': datetime.now().strftime('%H:%M:%S')
        }

    log_event('创建固定行数拆分任务', job_id=job_id, session_id=payload.get('session_id'), sheet_count=len(payload.get('sheet_names') or []), rows_per_file=payload.get('rows_per_file'))
    worker = threading.Thread(target=run_fixed_rows_split_job, args=(job_id, payload), daemon=True)
    worker.start()
    return jsonify({'job_id': job_id})



@bp.route('/download/<session_id>/<filename>')
def download_file(session_id, filename):
    output_dir = request.args.get('output_dir')
    if output_dir:
        output_dir = os.path.abspath(output_dir)
        candidate = os.path.abspath(os.path.join(output_dir, filename))
        if os.path.isfile(candidate):
            if is_allowed_download_dir(output_dir) and os.path.commonpath([output_dir, candidate]) == output_dir:
                return send_from_directory(output_dir, filename, as_attachment=True)
            return jsonify({'error': '输出目录未授权，无法下载'}), 403

    output_folder = request.args.get('output_folder')
    output_path = find_output_folder(session_id, output_folder)
    if output_path:
        output_path = os.path.abspath(output_path)
        candidate = os.path.abspath(os.path.join(output_path, filename))
        if os.path.exists(candidate) and os.path.commonpath([OUTPUT_DIR, candidate]) == OUTPUT_DIR:
            return send_from_directory(output_path, filename, as_attachment=True)

    base_path = get_output_base_path(session_id)
    if base_path:
        base_path = os.path.abspath(base_path)
        for walk_result in os.walk(base_path):
            root_dir = walk_result[0]
            files = walk_result[2]
            if filename in files:
                candidate = os.path.abspath(os.path.join(root_dir, filename))
                if os.path.commonpath([base_path, candidate]) == base_path:
                    return send_from_directory(root_dir, filename, as_attachment=True)
                return jsonify({'error': '访问被拒绝'}), 403
    return jsonify({'error': '文件不存在'}), 404



@bp.route('/download/merge/<filename>')
def download_merge_file(filename):
    output_dir = request.args.get('output_dir')
    if output_dir:
        output_dir = os.path.abspath(output_dir)
    else:
        output_dir = os.path.abspath(OUTPUT_DIR)
    candidate = os.path.abspath(os.path.join(output_dir, filename))
    if os.path.isfile(candidate):
        if is_allowed_download_dir(output_dir) and os.path.commonpath([output_dir, candidate]) == output_dir:
            return send_from_directory(output_dir, filename, as_attachment=True)
        return jsonify({'error': '输出目录未授权，无法下载'}), 403
    return jsonify({'error': '文件不存在'}), 404



@bp.route('/download-all/<session_id>')
def download_all(session_id):
    import zipfile
    output_dir = request.args.get('output_dir')
    if output_dir:
        output_path = os.path.abspath(output_dir)
    else:
        output_path = find_output_folder(session_id, request.args.get('output_folder'))
    if not output_path or not os.path.exists(output_path):
        return jsonify({'error': '找不到输出目录'}), 404
    if not is_allowed_download_dir(output_path):
        return jsonify({'error': '输出目录未授权，无法打包下载'}), 403

    zip_filename = f"{session_id}_all.zip"
    zip_path = os.path.join(OUTPUT_DIR, zip_filename)

    with zipfile.ZipFile(zip_path, 'w') as zipf:
        for walk_result in os.walk(output_path):
            root_dir = walk_result[0]
            files = walk_result[2]
            for filename in files:
                if filename.endswith('.xlsx'):
                    file_path = os.path.join(root_dir, filename)
                    zipf.write(file_path, os.path.relpath(file_path, output_path))

    return send_from_directory(OUTPUT_DIR, zip_filename, as_attachment=True)
