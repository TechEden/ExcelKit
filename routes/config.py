from flask import Blueprint
from core import *

bp = Blueprint('config', __name__)

@bp.route('/license/status', methods=['GET'])
def license_status():
    return jsonify(get_license_status())


@bp.route('/license/import', methods=['POST'])
def import_license():
    if 'license_file' not in request.files:
        return jsonify({'error': '请选择 license.json 授权文件'}), 400

    uploaded_file = request.files['license_file']
    if not uploaded_file.filename:
        return jsonify({'error': '请选择 license.json 授权文件'}), 400
    if not uploaded_file.filename.lower().endswith('.json'):
        return jsonify({'error': '授权文件必须是 .json 格式'}), 400

    try:
        license_data = json.load(uploaded_file.stream)
    except Exception as exc:
        log_event('导入授权文件失败：JSON 解析错误', level='warning', error=str(exc))
        return jsonify({'error': '授权文件内容不是有效 JSON'}), 400

    is_valid, message = validate_license_data(license_data)
    if not is_valid:
        log_event('导入授权文件失败：授权无效', level='warning', error=message)
        return jsonify({'error': message, 'license_status': get_license_status()}), 400

    write_license_file(license_data)
    status = get_license_status()
    log_event(
        '导入授权文件成功',
        machine_code=status.get('machine_code'),
        license_id=status.get('license_id'),
        plan_name=status.get('plan_name'),
        monthly_limit=status.get('monthly_limit'),
        monthly_remaining=status.get('monthly_remaining'),
        next_reset_at=status.get('next_reset_at'),
        expire_at=status.get('expire_at')
    )
    return jsonify({'message': '授权文件导入成功', 'license_status': status})


@bp.route('/logs/status', methods=['GET'])
def logs_status():
    log_path = os.path.abspath(LOG_FILE)
    exists = os.path.isfile(log_path)
    stat = os.stat(log_path) if exists else None
    return jsonify({
        'exists': exists,
        'filename': os.path.basename(log_path),
        'log_dir': LOG_DIR,
        'size': stat.st_size if stat else 0,
        'updated_at': datetime.fromtimestamp(stat.st_mtime).strftime('%Y-%m-%d %H:%M:%S') if stat else ''
    })


@bp.route('/logs/download', methods=['GET'])
def download_logs():
    log_path = os.path.abspath(LOG_FILE)
    if not os.path.isfile(log_path):
        log_event('用户尝试下载日志，但日志文件不存在', level='warning')
        return jsonify({'error': '暂时还没有生成日志文件，请先进行一次上传、拆分或合并操作。'}), 404
    log_event('用户下载运行日志', filename=os.path.basename(log_path), size=os.path.getsize(log_path))
    return send_from_directory(LOG_DIR, os.path.basename(log_path), as_attachment=True, download_name='运行日志_app.log')



@bp.route('/split-configs', methods=['GET'])
def split_configs():
    return jsonify({'configs': list_split_config_items()})



@bp.route('/split-configs/<config_id>', methods=['GET'])
def get_split_config(config_id):
    filepath = get_split_config_path(config_id)
    if not filepath or not os.path.isfile(filepath):
        return jsonify({'error': '找不到配置文件'}), 404
    try:
        data = read_split_config_file(filepath)
    except Exception as exc:
        return jsonify({'error': f'读取配置失败：{exc}'}), 500
    return jsonify({
        'config': data,
        'summary': summarize_split_config(data, config_id)
    })



@bp.route('/split-configs', methods=['POST'])
def save_split_config():
    data = request.get_json() or {}
    config_type = data.get('type')
    if config_type not in SPLIT_CONFIG_TYPES:
        return jsonify({'error': '配置类型无效'}), 400
    config_payload = data.get('config')
    if not isinstance(config_payload, dict):
        return jsonify({'error': '配置内容无效'}), 400

    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    internal_id = uuid.uuid4().hex
    name = (data.get('name') or '').strip() or get_default_split_config_name(config_type)
    config_key, filepath = build_unique_split_config_path(name)
    source_filename = (data.get('source_filename') or '').strip()
    config_data = {
        'id': internal_id,
        'file_key': config_key,
        'name': name[:120],
        'type': config_type,
        'type_label': SPLIT_CONFIG_TYPES[config_type],
        'source_filename': source_filename[:200],
        'created_at': now,
        'updated_at': now,
        'config': config_payload
    }
    if not filepath:
        return jsonify({'error': '配置文件路径无效'}), 500
    with open(filepath, 'w', encoding='utf-8') as f:
        json.dump(config_data, f, ensure_ascii=False, indent=2)
    return jsonify({
        'config': config_data,
        'summary': summarize_split_config(config_data, config_key)
    })



@bp.route('/cached-files')
def cached_files():
    items = []
    for root_dir, _, filenames in os.walk(UPLOAD_DIR):
        for filename in filenames:
            if not is_valid_excel_filename(filename):
                continue
            filepath = os.path.join(root_dir, filename)
            if not os.path.isfile(filepath) or not zipfile.is_zipfile(filepath):
                continue
            session_id = os.path.splitext(filename)[0]
            relative_dir = os.path.relpath(root_dir, UPLOAD_DIR)
            source_name = '' if relative_dir == '.' else os.path.basename(root_dir)
            if not source_name:
                match = re.match(r'^(.+?)_\d{8}_\d{6}$', session_id)
                source_name = match.group(1) if match else os.path.splitext(filename)[0]
            stat = os.stat(filepath)
            updated_at = datetime.fromtimestamp(stat.st_mtime).strftime('%Y-%m-%d %H:%M:%S')
            items.append({
                'session_id': session_id,
                'filename': filename,
                'name': source_name,
                'display_name': source_name,
                'source_filename': source_name,
                'file_size': stat.st_size,
                'size': stat.st_size,
                'updated_at': updated_at,
                'modified_at': updated_at
            })

    items.sort(key=lambda item: item['updated_at'], reverse=True)
    return jsonify({'files': items[:50], 'cached_files': items[:50]})



@bp.route('/use-cache', methods=['POST'])
def use_cache():
    try:
        data = request.json or {}
        session_id = data.get('session_id') or data.get('cache_id') or data.get('filename')
        if not session_id:
            return jsonify({'error': '缺少缓存文件'}), 400
        log_event('开始读取本地缓存', session_id=session_id)

        upload_path = find_upload_path(session_id)
        excel_file = find_excel_file(upload_path)
        if not upload_path or not excel_file:
            log_event('读取本地缓存失败：找不到缓存文件', level='warning', session_id=session_id)
            return jsonify({'error': '找不到缓存文件'}), 404

        filepath = resolve_upload_filepath(upload_path, excel_file)
        metadata = build_file_metadata(filepath, session_id, excel_file)
        log_event(
            '本地缓存读取完成',
            session_id=session_id,
            filename=excel_file,
            sheet_count=len(metadata.get('sheets', [])),
            file_size=os.path.getsize(filepath) if os.path.isfile(filepath) else 0
        )
        return jsonify(metadata)
    except Exception as e:
        log_exception('读取本地缓存异常', error=str(e))
        return jsonify({'error': str(e)}), 500




@bp.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        log_event('上传失败：请求中没有文件', level='warning')
        return jsonify({'error': '没有文件'}), 400

    uploaded_file = request.files['file']
    if not uploaded_file.filename:
        log_event('上传失败：没有选择文件', level='warning')
        return jsonify({'error': '没有选择文件'}), 400

    original_filename = os.path.basename(uploaded_file.filename.replace('\\', '/'))
    safe_filename = sanitize_filename(original_filename).strip(' ._')
    if not is_valid_excel_filename(safe_filename):
        log_event('上传失败：文件格式无效', level='warning', filename=original_filename)
        return jsonify({'error': '仅支持上传有效的 .xlsx 文件，请确认不是 .xls 或临时文件'}), 400

    log_event('开始上传 Excel 文件', filename=safe_filename)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    base_name = sanitize_filename(os.path.splitext(safe_filename)[0]).strip(' ._') or 'excel_file'
    session_id = f"{base_name}_{timestamp}"
    upload_path = os.path.join(UPLOAD_DIR, base_name)
    os.makedirs(upload_path, exist_ok=True)

    stored_filename = f"{session_id}.xlsx"
    filepath = os.path.join(upload_path, stored_filename)
    uploaded_file.save(filepath)
    file_size = os.path.getsize(filepath) if os.path.isfile(filepath) else 0
    log_event('上传文件已保存，准备校验并解析 Excel', session_id=session_id, filename=stored_filename, file_size=file_size)
    if not zipfile.is_zipfile(filepath):
        os.remove(filepath)
        log_event('上传失败：不是有效 xlsx 压缩包', level='warning', session_id=session_id, filename=stored_filename)
        return jsonify({'error': '上传的文件不是有效的 .xlsx 文件，请确认不是 .xls、临时文件或未保存完成的文件'}), 400

    try:
        metadata = build_file_metadata(filepath, session_id, stored_filename)
    except Exception as exc:
        log_exception('上传后解析 Excel 元数据失败', session_id=session_id, filename=stored_filename, error=str(exc))
        os.remove(filepath)
        return jsonify({'error': f'文件解析失败：{exc}'}), 500
    log_event(
        '上传并解析 Excel 完成',
        session_id=session_id,
        filename=stored_filename,
        sheet_count=len(metadata.get('sheets', [])),
        file_size=file_size
    )
    return jsonify(metadata)



@bp.route('/sheet_data', methods=['POST'])
def sheet_data():
    try:
        data = request.json
        session_id = data.get('session_id')
        sheet_name = data.get('sheet_name', '')
        header_rows = data.get('header_rows', 1)
        value_columns = normalize_column_list(data.get('value_columns', []), 16384)
        include_values = bool(data.get('include_values', bool(value_columns)))

        upload_path = find_upload_path(session_id)
        excel_file = find_excel_file(upload_path)

        if not upload_path or not excel_file:
            log_event('读取 Sheet 数据失败：找不到 Excel 文件', level='warning', session_id=session_id, sheet_name=sheet_name)
            return jsonify({'error': '找不到Excel文件'}), 400

        filepath = resolve_upload_filepath(upload_path, excel_file)
        log_event('开始读取 Sheet 数据', session_id=session_id, sheet_name=sheet_name, header_rows=header_rows, include_values=include_values)
        wb = None
        wb_values = None
        try:
            wb, _ = load_workbook_with_style_fallback(filepath, read_only=True, data_only=False, keep_links=False)
            wb_values, _ = load_workbook_with_style_fallback(filepath, read_only=True, data_only=True, keep_links=False)

            ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
            ws_values = wb_values[ws.title] if ws.title in wb_values.sheetnames else wb_values.active
            resolved_sheet_name = ws.title

            # 只读模式按需读取表头行和目标列，避免加载共同字段时把整本工作簿展开到内存。
            title_row = header_rows if header_rows >= 1 else 1
            total_rows = ws.max_row or ws_values.max_row or 0
            total_columns = ws.max_column or ws_values.max_column or 0
            header_max_col = total_columns or None
            formula_header_cells = next(
                ws.iter_rows(min_row=title_row, max_row=title_row, max_col=header_max_col),
                ()
            )
            value_header_cells = next(
                ws_values.iter_rows(min_row=title_row, max_row=title_row, max_col=header_max_col),
                ()
            )
            total_columns = max(total_columns, len(formula_header_cells), len(value_header_cells))
            headers = []
            for col in range(1, total_columns + 1):
                src_cell = formula_header_cells[col - 1] if col <= len(formula_header_cells) else None
                value_cell = value_header_cells[col - 1] if col <= len(value_header_cells) else None
                src_value = getattr(src_cell, 'value', None)
                value_value = getattr(value_cell, 'value', None)
                cell_value = value_value if getattr(src_cell, 'data_type', None) == 'f' or is_formula_value(src_value) else src_value
                headers.append({
                    'column': col,
                    'letter': get_column_letter(col),
                    'value': cell_value if cell_value else f'列{col}'
                })

            column_values = {}
            if include_values:
                split_data_start = header_rows + 1
                target_columns = value_columns or list(range(1, total_columns + 1))
                target_columns = [col for col in target_columns if 1 <= col <= total_columns]
                value_sets = {col: set() for col in target_columns}
                max_target_col = max(target_columns) if target_columns else 0
                if max_target_col:
                    for row_values in ws_values.iter_rows(
                        min_row=split_data_start,
                        max_row=total_rows or None,
                        max_col=max_target_col,
                        values_only=True
                    ):
                        for col in target_columns:
                            if col <= len(row_values):
                                cell_value = row_values[col - 1]
                                if cell_value is not None:
                                    value_sets[col].add(str(cell_value))
                column_values = {col: sorted(values) for col, values in value_sets.items()}
        finally:
            close_workbook_safely(wb)
            close_workbook_safely(wb_values)

        response = {
            'headers': headers,
            'column_values': column_values,
            'total_rows': total_rows,
            'total_columns': total_columns
        }
        log_event(
              'Sheet 数据读取完成',
              session_id=session_id,
              sheet_name=resolved_sheet_name,
              header_count=len(headers),
              total_rows=total_rows,
              total_columns=total_columns
        )
        return jsonify(response)
    except Exception as e:
        log_exception('读取 Sheet 数据异常', error=str(e))
        return jsonify({'error': str(e)}), 500



@bp.route('/preview', methods=['POST'])
def preview():
    wb = None
    wb_values = None
    try:
        data = request.json
        session_id = data.get('session_id')
        sheet_name = data.get('sheet_name', '')
        header_rows = data.get('header_rows', 1)
        row_limit = data.get('row_limit', 100)

        upload_path = find_upload_path(session_id)
        excel_file = find_excel_file(upload_path)

        if not upload_path or not excel_file:
            return jsonify({'error': '找不到Excel文件'}), 400

        filepath = resolve_upload_filepath(upload_path, excel_file)
        wb, _ = load_workbook_with_style_fallback(filepath, read_only=True, data_only=False, keep_links=False)
        wb_values, _ = load_workbook_with_style_fallback(filepath, read_only=True, data_only=True, keep_links=False)
        ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
        ws_values = wb_values[ws.title] if ws.title in wb_values.sheetnames else wb_values.active

        # Get headers from title row
        title_row = header_rows if header_rows >= 1 else 1
        headers = []
        total_rows = ws.max_row or ws_values.max_row or 0
        total_columns = ws.max_column or ws_values.max_column or 0
        formula_header_cells = next(
            ws.iter_rows(min_row=title_row, max_row=title_row, max_col=total_columns or None),
            ()
        )
        value_header_cells = next(
            ws_values.iter_rows(min_row=title_row, max_row=title_row, max_col=total_columns or None),
            ()
        )
        total_columns = max(total_columns, len(formula_header_cells), len(value_header_cells))
        for col in range(1, total_columns + 1):
            src_cell = formula_header_cells[col - 1] if col <= len(formula_header_cells) else None
            value_cell = value_header_cells[col - 1] if col <= len(value_header_cells) else None
            src_value = getattr(src_cell, 'value', None)
            value_value = getattr(value_cell, 'value', None)
            cell_value = value_value if getattr(src_cell, 'data_type', None) == 'f' or is_formula_value(src_value) else src_value
            headers.append(cell_value if cell_value else f'列{col}')

        # Get data rows
        data_start = header_rows + 1
        data_rows = []
        max_row = min(data_start + row_limit - 1, total_rows)
        if max_row >= data_start and total_columns > 0:
            for row_values in ws_values.iter_rows(
                min_row=data_start,
                max_row=max_row,
                max_col=total_columns,
                values_only=True
            ):
                data_rows.append(list(row_values))

        return jsonify({
            'headers': headers,
            'data': data_rows,
            'total_data_rows': max(total_rows - header_rows, 0)
        })
    except Exception as e:
        import traceback
        print(f"Error in preview: {str(e)}")
        print(traceback.format_exc())
        return jsonify({'error': str(e)}), 500
    finally:
        if wb:
            close_workbook_safely(wb)
        if wb_values:
            close_workbook_safely(wb_values)



@bp.route('/stats', methods=['POST'])
def stats():
    wb = None
    wb_values = None
    try:
        data = request.json
        session_id = data.get('session_id')
        sheet_name = data.get('sheet_name', '')
        header_rows = data.get('header_rows', 1)

        upload_path = find_upload_path(session_id)
        excel_file = find_excel_file(upload_path)
        if not upload_path or not excel_file:
            return jsonify({'error': '找不到Excel文件'}), 400

        filepath = resolve_upload_filepath(upload_path, excel_file)
        sample_limit = max(200, min(int(data.get('sample_limit') or 5000), 20000))
        wb, _ = load_workbook_with_style_fallback(filepath, read_only=True, data_only=False, keep_links=False)
        wb_values, _ = load_workbook_with_style_fallback(filepath, read_only=True, data_only=True, keep_links=False)
        ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
        ws_values = wb_values[ws.title] if ws.title in wb_values.sheetnames else wb_values.active

        title_row = header_rows if header_rows >= 1 else 1
        data_start = header_rows + 1
        total_rows = ws.max_row or ws_values.max_row or 0
        total_columns = ws.max_column or ws_values.max_column or 0
        total_data_rows = max(total_rows - header_rows, 0)
        sampled_rows = min(total_data_rows, sample_limit)
        total_cells = sampled_rows * total_columns
        non_empty_cells = 0
        columns = []

        formula_header_cells = next(
            ws.iter_rows(min_row=title_row, max_row=title_row, max_col=total_columns or None),
            ()
        )
        value_header_cells = next(
            ws_values.iter_rows(min_row=title_row, max_row=title_row, max_col=total_columns or None),
            ()
        )
        total_columns = max(total_columns, len(formula_header_cells), len(value_header_cells))
        profiles = []
        for col in range(1, total_columns + 1):
            src_cell = formula_header_cells[col - 1] if col <= len(formula_header_cells) else None
            value_cell = value_header_cells[col - 1] if col <= len(value_header_cells) else None
            src_value = getattr(src_cell, 'value', None)
            value_value = getattr(value_cell, 'value', None)
            header_value = value_value if getattr(src_cell, 'data_type', None) == 'f' or is_formula_value(src_value) else src_value
            profiles.append({
                'column': col,
                'letter': get_column_letter(col),
                'name': header_value if header_value else f'列{col}',
                'non_null': 0,
                'unique_values': set(),
                'samples': [],
                'type_counts': {},
                'numeric_values': []
            })

        max_data_row = header_rows + sampled_rows
        if sampled_rows > 0 and total_columns > 0:
            for row_values in ws_values.iter_rows(
                min_row=data_start,
                max_row=max_data_row,
                max_col=total_columns,
                values_only=True
            ):
                for idx, value in enumerate(row_values[:total_columns]):
                    if value is None:
                        continue
                    profile = profiles[idx]
                    profile['non_null'] += 1
                    non_empty_cells += 1
                    value_text = str(value)
                    if len(profile['unique_values']) < 1000:
                        profile['unique_values'].add(value_text)
                    if len(profile['samples']) < 3 and value_text not in profile['samples']:
                        profile['samples'].append(value_text[:80])

                    value_type = get_profile_value_type(value)
                    if value_type:
                        profile['type_counts'][value_type] = profile['type_counts'].get(value_type, 0) + 1
                    if value_type == '数值' and not isinstance(value, bool):
                        profile['numeric_values'].append(float(value))

        for profile in profiles:
            null_count = sampled_rows - profile['non_null']
            profile_type = infer_profile_type(profile['type_counts'])
            numeric_values = profile['numeric_values']
            numeric_stats = None
            if profile_type == '数值' and numeric_values:
                numeric_stats = {
                    'min': format_profile_number(min(numeric_values)),
                    'max': format_profile_number(max(numeric_values)),
                    'avg': format_profile_number(sum(numeric_values) / len(numeric_values)),
                    'median': format_profile_number(median(numeric_values))
                }
            columns.append({
                'column': profile['column'],
                'letter': profile['letter'],
                'name': profile['name'],
                'non_null': profile['non_null'],
                'null_count': null_count,
                'null_percent': round((null_count / sampled_rows) * 100, 1) if sampled_rows else 0,
                'unique_count': len(profile['unique_values']),
                'type': profile_type,
                'numeric_stats': numeric_stats,
                'samples': profile['samples']
            })

        return jsonify({
            'filename': excel_file,
            'sheet_name': ws.title,
            'header_rows': header_rows,
            'total_rows': total_rows,
            'total_data_rows': total_data_rows,
            'total_columns': total_columns,
            'total_cells': total_data_rows * total_columns,
            'sampled_rows': sampled_rows,
            'sample_limit': sample_limit,
            'is_sampled': sampled_rows < total_data_rows,
            'non_empty_cells': non_empty_cells,
            'empty_cells': total_cells - non_empty_cells,
            'empty_percent': round(((total_cells - non_empty_cells) / total_cells) * 100, 1) if total_cells else 0,
            'columns': columns
        })
    except Exception as e:
        import traceback
        print(f"Error in stats: {str(e)}")
        print(traceback.format_exc())
        return jsonify({'error': str(e)}), 500
    finally:
        close_workbook_safely(wb)
        close_workbook_safely(wb_values)
