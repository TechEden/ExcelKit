from flask import Blueprint
from core import *

bp = Blueprint('advanced', __name__)

@bp.route('/split_advanced', methods=['POST'])
def split_advanced():
    job_id = None
    wb = None
    wb_values = None
    out_wb = None
    try:
        data = request.json
        job_id = data.get('job_id')
        session_id = data.get('session_id')
        selected_sheet_names = data.get('sheet_names', [])
        sheet_configs = data.get('sheet_configs', {})
        split_column = data.get('split_column')
        header_rows = data.get('header_rows', 1)
        group_values = data.get('group_values', [])
        output_base_dir = data.get('output_base_dir', '')
        output_path_mode = data.get('output_path_mode', 'by_file_time')
        split_category_name = data.get('split_category_name') or split_column or '共同字段'
        category_archive_root_name = data.get('category_archive_root_name') or split_category_name or '分类拆分'
        file_suffix = data.get('file_suffix', '')
        keep_other_sheets = data.get('keep_other_sheets', False)
        keep_sheet_names = data.get('keep_sheet_names', [])
        limit_keep_sheets = data.get('limit_keep_sheets', False)
        preserve_formulas = data.get('preserve_formulas', False)
        requested_output_columns = data.get('output_columns', [])
        requested_formula_columns = data.get('formula_columns', [])

        if job_id:
            update_split_job(job_id, status='running', stage='正在准备多 Sheet 拆分', processed=0, total=0, percent=0)
        log_event('开始执行按分类多 Sheet 拆分', job_id=job_id or '', session_id=session_id, sheet_count=len(selected_sheet_names), split_column=split_column, group_count=len(group_values or []))

        if not session_id or not selected_sheet_names:
            return jsonify({'error': '缺少必要参数'}), 400

        if not sheet_configs:
            if not split_column:
                return jsonify({'error': '缺少必要参数'}), 400
            try:
                split_column = int(split_column)
                header_rows = int(header_rows)
            except (TypeError, ValueError):
                return jsonify({'error': '表头范围或拆分字段无效'}), 400

        if job_id:
            ensure_split_not_cancelled(job_id)
        upload_path = find_upload_path(session_id)
        excel_file = find_excel_file(upload_path)

        if not excel_file:
            return jsonify({'error': '找不到Excel文件'}), 400

        filepath = resolve_upload_filepath(upload_path, excel_file)
        base_name = os.path.splitext(excel_file)[0]

        advanced_feature_labels = get_enabled_advanced_feature_labels(data)
        license_status = None

        if job_id:
            ensure_split_not_cancelled(job_id)
            update_split_job(job_id, stage='正在读取原始 Excel 文件')
        wb, _ = load_workbook_with_style_fallback(filepath)
        if job_id:
            ensure_split_not_cancelled(job_id)
            update_split_job(job_id, stage='正在读取公式缓存值')
        wb_values, _ = load_workbook_with_style_fallback(filepath, data_only=True)
        normalized_sheet_names = normalize_sheet_names(selected_sheet_names, wb.sheetnames)
        selected_keep_sheet_names = normalize_sheet_names(keep_sheet_names, wb.sheetnames, excluded_sheet_names=normalized_sheet_names)

        if not normalized_sheet_names:
            return jsonify({'error': '没有找到可输出的 Sheet'}), 400

        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        default_folder = build_multi_sheet_output_folder(normalized_sheet_names, timestamp)
        common_output_dir, output_folder, relative_output_folder = build_category_split_output_path(
            base_name,
            default_folder,
            timestamp,
            output_base_dir,
            output_path_mode,
            split_category_name,
            category_archive_root_name
        )
        mode = normalize_split_output_path_mode(output_path_mode)
        archive_root = get_split_archive_root(output_base_dir, base_name, category_archive_root_name) if mode == 'by_category_time' else None
        response_output_dir = archive_root if mode == 'by_category_time' else common_output_dir
        if mode == 'by_file_time':
            os.makedirs(common_output_dir, exist_ok=True)
            register_download_dir(common_output_dir)
        elif archive_root:
            os.makedirs(archive_root, exist_ok=True)
            register_download_dir(archive_root)

        sheet_runtime_configs = {}
        output_group_values = []
        if job_id:
            ensure_split_not_cancelled(job_id)
            update_split_job(job_id, stage='正在整理多 Sheet 拆分规则')
        for sheet_title in normalized_sheet_names:
            if job_id:
                ensure_split_not_cancelled(job_id)
                update_split_job(job_id, stage=f'正在读取 Sheet 配置：{sheet_title}', current_sheet=sheet_title)
            ws = wb[sheet_title]

            sheet_config = sheet_configs.get(sheet_title, {}) if isinstance(sheet_configs, dict) else {}
            try:
                current_header_rows = int(sheet_config.get('header_rows', header_rows))
                current_split_column = int(sheet_config.get('split_column', split_column))
            except (TypeError, ValueError):
                return jsonify({'error': f'Sheet「{sheet_title}」的表头范围或拆分字段无效'}), 400

            current_group_values = sheet_config.get('group_values', group_values)
            current_output_columns = sheet_config.get('output_columns', requested_output_columns)
            current_formula_columns = sheet_config.get('formula_columns', requested_formula_columns)
            current_preserve_formulas = sheet_config.get('preserve_formulas', preserve_formulas)

            if not current_split_column:
                return jsonify({'error': f'Sheet「{sheet_title}」缺少拆分字段'}), 400

            output_columns = normalize_output_columns(current_output_columns, ws.max_column)
            formula_columns = normalize_formula_columns(current_formula_columns, ws.max_column)
            selected_values = [str(v) for v in current_group_values]
            for value in selected_values:
                if value not in output_group_values:
                    output_group_values.append(value)

            sheet_runtime_configs[sheet_title] = {
                'header_rows': current_header_rows,
                'split_column': current_split_column,
                'group_values': set(selected_values),
                'output_columns': output_columns,
                'formula_columns': formula_columns,
                'preserve_formulas': current_preserve_formulas
            }

        if not output_group_values:
            return jsonify({'error': '请至少选择一个拆分值'}), 400

        if advanced_feature_labels:
            allowed, license_message, license_status = consume_advanced_license_quota()
            if not allowed:
                if job_id:
                    update_split_job(
                        job_id,
                        status='error',
                        stage='增强功能授权校验失败',
                        error=license_message,
                        license_status=license_status,
                        advanced_features=advanced_feature_labels
                    )
                return jsonify({
                    'error': license_message,
                    'code': 'ADVANCED_LICENSE_LIMIT',
                    'license_status': license_status,
                    'advanced_features': advanced_feature_labels
                }), 403

        suffix = f"_{sanitize_filename(file_suffix)}" if file_suffix else ""
        results = []
        used_filenames = set()
        total_groups = len(output_group_values)
        if job_id:
            update_split_job(
                job_id,
                stage=f'已找到 {total_groups} 个拆分值，准备生成结果文件',
                total=total_groups,
                processed=0,
                percent=0,
                current_sheet='',
                current_group='',
                current_rows=0
            )
        for group_index, group_value in enumerate(output_group_values, 1):
            if job_id:
                ensure_split_not_cancelled(job_id)
                update_split_job(
                    job_id,
                    stage=f'正在处理拆分值：{group_value}',
                    current_group=group_value,
                    current_sheet='',
                    current_rows=0,
                    processed=group_index - 1,
                    total=total_groups,
                    percent=round(((group_index - 1) / total_groups) * 100) if total_groups else 100
                )
            if keep_other_sheets:
                out_wb, _ = load_workbook_with_style_fallback(filepath)
            else:
                out_wb = Workbook()
            if keep_other_sheets and limit_keep_sheets:
                prune_workbook_sheets(out_wb, normalized_sheet_names + selected_keep_sheet_names)
            if not keep_other_sheets:
                out_wb.remove(out_wb.active)

            results_by_sheet = []
            included_sheet_names = []
            for sheet_title in normalized_sheet_names:
                if job_id:
                    ensure_split_not_cancelled(job_id)
                    update_split_job(
                        job_id,
                        stage=f'正在扫描 Sheet：{sheet_title}',
                        current_group=group_value,
                        current_sheet=sheet_title,
                        current_rows=0
                    )
                ws = wb[sheet_title]
                ws_values = wb_values[sheet_title] if sheet_title in wb_values.sheetnames else wb_values.active
                config = sheet_runtime_configs[sheet_title]
                current_header_rows = config['header_rows']
                current_split_column = config['split_column']
                output_columns = config['output_columns']
                formula_columns = config['formula_columns']
                current_preserve_formulas = config['preserve_formulas']

                matched_rows = []
                if group_value in config['group_values']:
                    start_row = 1 + current_header_rows
                    end_row = ws.max_row
                    
                    src_rows = ws.iter_rows(min_row=start_row, max_row=end_row, min_col=current_split_column, max_col=current_split_column, values_only=False)
                    value_rows = ws_values.iter_rows(min_row=start_row, max_row=end_row, min_col=current_split_column, max_col=current_split_column, values_only=False)
                    
                    for row_idx, (src_cell, value_cell) in enumerate(zip(src_rows, value_rows), start_row):
                        if job_id and row_idx % 500 == 0:
                            ensure_split_not_cancelled(job_id)
                        cell_value = get_display_cell_value(src_cell[0], value_cell[0])
                        if cell_value is None:
                            continue
                        if str(cell_value) == group_value:
                            matched_rows.append(row_idx)

                if not matched_rows:
                    if keep_other_sheets and sheet_title in out_wb.sheetnames:
                        out_wb.remove(out_wb[sheet_title])
                    continue

                if job_id:
                    update_split_job(
                        job_id,
                        stage=f'正在写入 Sheet：{sheet_title}',
                        current_group=group_value,
                        current_sheet=sheet_title,
                        current_rows=len(matched_rows)
                    )
                if keep_other_sheets:
                    if sheet_title not in out_wb.sheetnames:
                        raise ValueError(f'找不到Sheet: {sheet_title}')
                    new_ws = out_wb[sheet_title]
                    clear_worksheet(new_ws)
                else:
                    new_ws = out_wb.create_sheet(sanitize_sheet_title(sheet_title))

                copy_selected_column_widths(ws, new_ws, output_columns)

                if job_id:
                    ensure_split_not_cancelled(job_id)
                    update_split_job(
                        job_id,
                        stage=f'正在写入表头：{sheet_title}',
                        current_group=group_value,
                        current_sheet=sheet_title,
                        current_rows=len(matched_rows)
                    )
                for src_row in range(1, current_header_rows + 1):
                    copy_selected_columns_row(ws, ws_values, new_ws, src_row, src_row, output_columns, current_preserve_formulas, formula_columns)

                if job_id:
                    ensure_split_not_cancelled(job_id)
                    update_split_job(
                        job_id,
                        stage=f'正在写入数据：{sheet_title}',
                        current_group=group_value,
                        current_sheet=sheet_title,
                        current_rows=len(matched_rows)
                    )
                for idx, src_row in enumerate(matched_rows):
                    if job_id and idx % 200 == 0:
                        ensure_split_not_cancelled(job_id)
                    dst_row = idx + current_header_rows + 1
                    copy_selected_columns_row(ws, ws_values, new_ws, src_row, dst_row, output_columns, current_preserve_formulas, formula_columns)

                copy_selected_merged_cells(ws, new_ws, output_columns)

                for src_row in range(1, current_header_rows + 1):
                    if ws.row_dimensions[src_row].height:
                        new_ws.row_dimensions[src_row].height = ws.row_dimensions[src_row].height
                for idx, src_row in enumerate(matched_rows):
                    dst_row = idx + current_header_rows + 1
                    if ws.row_dimensions[src_row].height:
                        new_ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height

                results_by_sheet.append({
                    'sheet_name': sheet_title,
                    'row_count': len(matched_rows)
                })
                included_sheet_names.append(sheet_title)

            if not included_sheet_names:
                if job_id:
                    update_split_job(
                        job_id,
                        stage=f'拆分值「{group_value}」没有匹配数据，已跳过',
                        current_group=group_value,
                        current_sheet='',
                        current_rows=0
                    )
                if out_wb.sheetnames:
                    close_workbook_safely(out_wb)
                out_wb = None
                continue

            safe_group_value = sanitize_filename(group_value) or '空白'
            sheet_name_part = build_sheet_filename_part(included_sheet_names)
            output_group_dir = common_output_dir
            if mode == 'by_category_time':
                output_group_dir, _, _ = build_category_split_output_path(
                    base_name,
                    default_folder,
                    timestamp,
                    output_base_dir,
                    output_path_mode,
                    split_category_name,
                    category_archive_root_name,
                    group_value
                )
                os.makedirs(output_group_dir, exist_ok=True)
                register_download_dir(output_group_dir)
            output_filename = build_split_result_filename(included_sheet_names, group_value, file_suffix)
            if output_filename in used_filenames:
                counter = 2
                while True:
                    candidate_filename = sanitize_filename(f"{sheet_name_part}_{safe_group_value}_{counter}{suffix}.xlsx")
                    if candidate_filename not in used_filenames:
                        output_filename = candidate_filename
                        break
                    counter += 1
            used_filenames.add(output_filename)
            output_filepath = os.path.join(output_group_dir, output_filename)
            if job_id:
                ensure_split_not_cancelled(job_id)
                update_split_job(
                    job_id,
                    stage=f'正在保存文件：{output_filename}',
                    current_group=group_value,
                    current_sheet='',
                    current_rows=0
                )
            mark_workbook_for_formula_recalculation(out_wb)
            out_wb.save(output_filepath)
            close_workbook_safely(out_wb)
            out_wb = None

            results.append({
                'filename': output_filename,
                'group_value': group_value,
                'sheet_count': len(included_sheet_names),
                'sheet_names': included_sheet_names,
                'sheet_results': results_by_sheet,
                'folder': output_group_dir,
                'output_dir': output_group_dir
            })
            if job_id:
                update_split_job(
                    job_id,
                    stage=f'已完成：{output_filename}',
                    processed=group_index,
                    total=total_groups,
                    percent=round((group_index / total_groups) * 100) if total_groups else 100
                )

        close_workbook_safely(wb)
        wb = None
        close_workbook_safely(wb_values)
        wb_values = None

        response = {
            'results': results,
            'session_id': session_id,
            'output_dir': response_output_dir,
            'output_folder': relative_output_folder or output_folder,
            'total': len(output_group_values),
            'processed': len(results),
            'license_status': license_status,
            'advanced_features': advanced_feature_labels
        }
        if job_id:
            update_split_job(
                job_id,
                status='done',
                stage='多 Sheet 拆分完成',
                percent=100,
                current_group='',
                current_sheet='',
                current_rows=0,
                result=response
            )
        log_event('按分类多 Sheet 拆分完成', job_id=job_id or '', session_id=session_id, total=len(output_group_values), processed=len(results), advanced_features=advanced_feature_labels, output_dir=response_output_dir)
        return jsonify(response)

    except SplitCancelled as e:
        close_workbook_safely(out_wb)
        close_workbook_safely(wb)
        close_workbook_safely(wb_values)
        if job_id:
            update_split_job(
                job_id,
                status='cancelled',
                stage=str(e),
                current_group='',
                current_sheet='',
                current_rows=0,
                cancel_requested=False
            )
        log_event('按分类多 Sheet 拆分已取消', level='warning', job_id=job_id or '', reason=str(e))
        return jsonify({'cancelled': True, 'error': str(e)})
    except Exception as e:
        log_exception('按分类多 Sheet 拆分异常', job_id=job_id or '', error=str(e))
        close_workbook_safely(out_wb)
        close_workbook_safely(wb)
        close_workbook_safely(wb_values)
        if job_id:
            update_split_job(
                job_id,
                status='error',
                stage='多 Sheet 拆分失败',
                current_group='',
                current_sheet='',
                current_rows=0,
                error=str(e)
            )
        return jsonify({'error': str(e)}), 500
