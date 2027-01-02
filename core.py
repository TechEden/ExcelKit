from flask import Flask, render_template, request, jsonify, send_from_directory, g
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
import logging
from logging.handlers import RotatingFileHandler
import base64
import getpass
import hashlib
import copy
import os
import platform
import subprocess
import uuid
import threading
import json
import time
import traceback
from datetime import datetime
from statistics import median
from itertools import zip_longest
import re
import zipfile
import tempfile
import xml.etree.ElementTree as ET
from flask_cors import CORS

from excel_utils import (
    close_workbook_safely,
    create_excel_copy_without_styles,
    find_excel_file,
    get_display_cell_value,
    is_formula_value,
    is_openpyxl_stylesheet_error,
    is_valid_excel_filename,
    load_workbook_with_style_fallback,
    read_xlsx_sheet_names_from_archive,
    sanitize_filename,
    sanitize_sheet_title,
)

try:
    from cryptography.exceptions import InvalidSignature
    from cryptography.hazmat.primitives import serialization
except Exception:
    class InvalidSignature(Exception):
        pass
    serialization = None


def get_allowed_cors_origins():
    configured_origins = os.environ.get('CORS_ORIGINS', '').strip()
    if configured_origins:
        return [origin.strip() for origin in configured_origins.split(',') if origin.strip()]
    port = os.environ.get('FLASK_PORT', '5001')
    return [
        f'http://127.0.0.1:{port}',
        f'http://localhost:{port}'
    ]


BASE_DIR = os.path.dirname(__file__)
DATA_DIR = os.path.abspath(os.environ.get('APP_DATA_DIR', BASE_DIR))

app = Flask(__name__)
CORS(app, resources={
    r"/*": {
        "origins": get_allowed_cors_origins()
    }
})
UPLOAD_DIR = os.path.join(DATA_DIR, 'uploads')
OUTPUT_DIR = os.path.join(DATA_DIR, 'output')
CONFIG_DIR = os.path.join(DATA_DIR, 'configs')
SPLIT_CONFIG_DIR = os.path.join(CONFIG_DIR, 'split')
LICENSE_DIR = os.path.join(DATA_DIR, 'license')
LOG_DIR = os.path.join(DATA_DIR, 'logs')
LOG_FILE = os.path.join(LOG_DIR, 'app.log')
LICENSE_FILE = os.path.abspath(os.environ.get('APP_LICENSE_FILE', os.path.join(LICENSE_DIR, 'license.json')))
LICENSE_USAGE_FILE = os.path.abspath(os.environ.get('APP_LICENSE_USAGE_FILE', os.path.join(LICENSE_DIR, 'usage_state.json')))
LICENSE_PUBLIC_KEY_FILE = os.path.abspath(os.environ.get('APP_LICENSE_PUBLIC_KEY_FILE', os.path.join(LICENSE_DIR, 'public_key.pem')))
LICENSE_PUBLIC_KEY_TEXT = os.environ.get('APP_LICENSE_PUBLIC_KEY', '').strip()
LICENSE_CHECK_ENABLED = True
DEFAULT_TRIAL_LIMIT = 8
TRIAL_LICENSE_SIGNATURE = 'mMkfD6j3VE38z+jHRImCWVtZuZoYoOccYiPmsnFECbPdt+8tmOCe+4pHdc0nPkQ/DCjy5boGwgIJl29BMyluCw=='
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(SPLIT_CONFIG_DIR, exist_ok=True)
os.makedirs(LICENSE_DIR, exist_ok=True)
os.makedirs(LOG_DIR, exist_ok=True)
SPLIT_JOBS = {}
SPLIT_JOBS_LOCK = threading.Lock()
MERGE_JOBS = {}
MERGE_JOBS_LOCK = threading.Lock()
LICENSE_LOCK = threading.Lock()
MACHINE_CODE_VERSION = 'device-fingerprint-v2'
LICENSE_VERSION = 'vip-monthly-v1'
LICENSE_SIGNATURE_ALG = 'Ed25519'
MACHINE_FINGERPRINT_CACHE = None
MERGE_FALLBACK_FONT_NAME = '宋体'
MERGE_FALLBACK_FONT_SIZE = 9
MERGE_FALLBACK_ALIGNMENT = Alignment(horizontal='center', vertical='center')
MERGE_FALLBACK_ALIGNMENT_WRAP = Alignment(horizontal='center', vertical='center', wrap_text=True)
ALLOWED_DOWNLOAD_DIRS = {os.path.abspath(OUTPUT_DIR)}
ALLOWED_DOWNLOAD_DIRS_LOCK = threading.Lock()


def setup_app_logger():
    logger = logging.getLogger('excel_split_tool')
    logger.setLevel(logging.INFO)
    log_path = os.path.abspath(LOG_FILE)
    has_file_handler = any(
        isinstance(handler, RotatingFileHandler) and getattr(handler, 'baseFilename', '') == log_path
        for handler in logger.handlers
    )
    if not has_file_handler:
        handler = RotatingFileHandler(log_path, maxBytes=5 * 1024 * 1024, backupCount=5, encoding='utf-8')
        handler.setFormatter(logging.Formatter(
            '%(asctime)s [%(levelname)s] [%(threadName)s] %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S'
        ))
        logger.addHandler(handler)
    logger.propagate = False

    app.logger.setLevel(logging.INFO)
    for handler in logger.handlers:
        if handler not in app.logger.handlers:
            app.logger.addHandler(handler)
    return logger


APP_LOGGER = setup_app_logger()


def normalize_log_value(value, max_length=500):
    if isinstance(value, (list, tuple, set)):
        text = ', '.join(str(item) for item in list(value)[:20])
        if len(value) > 20:
            text += f' ... 共{len(value)}项'
    elif isinstance(value, dict):
        text = json.dumps(value, ensure_ascii=False, default=str)
    else:
        text = str(value)
    text = text.replace('\n', '\\n').replace('\r', '\\r')
    return text if len(text) <= max_length else text[:max_length] + '...'


def log_event(message, level='info', **context):
    details = ''
    if context:
        details = ' | ' + ' '.join(f'{key}={normalize_log_value(value)}' for key, value in context.items())
    log_method = getattr(APP_LOGGER, level, APP_LOGGER.info)
    log_method(f'{message}{details}')


def log_exception(message, **context):
    context['traceback'] = traceback.format_exc()
    log_event(message, level='error', **context)


def should_log_request_path(path):
    if not path or path.startswith('/static/'):
        return False
    if path in {'/favicon.ico', '/@vite/client'}:
        return False
    if path.startswith('/split/progress/') or path.startswith('/merge/progress/'):
        return False
    return True


@app.before_request
def remember_request_started_at():
    g.request_started_at = time.time()


@app.after_request
def write_request_log(response):
    try:
        path = request.path
        if should_log_request_path(path):
            started_at = getattr(g, 'request_started_at', None)
            duration_ms = round((time.time() - started_at) * 1000) if started_at else None
            level = 'error' if response.status_code >= 500 else 'warning' if response.status_code >= 400 else 'info'
            log_event(
                '接口完成',
                level=level,
                method=request.method,
                path=path,
                status=response.status_code,
                duration_ms=duration_ms,
                endpoint=request.endpoint or ''
            )
    except Exception:
        APP_LOGGER.exception('写入请求日志失败')
    return response


@app.route('/@vite/client')
def vite_client():
    return '', 204


def is_license_check_enabled():
    return LICENSE_CHECK_ENABLED


def normalize_fingerprint_value(value):
    return str(value or '').strip()


def hash_fingerprint_value(value):
    text = normalize_fingerprint_value(value).lower()
    if not text:
        return ''
    return hashlib.sha256(text.encode('utf-8')).hexdigest()[:16]


def run_fingerprint_command(command, timeout=2):
    try:
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=timeout,
            check=False
        )
        if result.returncode != 0:
            return ''
        return (result.stdout or '').strip()
    except Exception:
        return ''


def first_useful_line(text, ignored_prefixes=()):
    for raw_line in str(text or '').splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if any(line.lower().startswith(prefix.lower()) for prefix in ignored_prefixes):
            continue
        return line
    return ''


def extract_quoted_fingerprint_value(text, key):
    match = re.search(rf'"{re.escape(key)}"\s*=\s*"([^"]+)"', str(text or ''))
    return normalize_fingerprint_value(match.group(1)) if match else ''


def get_cpu_fingerprint():
    system = platform.system().lower()
    candidates = [
        os.environ.get('PROCESSOR_IDENTIFIER', ''),
        platform.processor(),
        platform.machine()
    ]

    if system == 'darwin':
        candidates.append(run_fingerprint_command(['sysctl', '-n', 'machdep.cpu.brand_string']))
    elif system == 'windows':
        candidates.append(first_useful_line(
            run_fingerprint_command(['wmic', 'cpu', 'get', 'ProcessorId,Name']),
            ignored_prefixes=('ProcessorId', 'Name')
        ))
    elif system == 'linux':
        try:
            with open('/proc/cpuinfo', 'r', encoding='utf-8', errors='ignore') as f:
                for line in f:
                    if line.lower().startswith(('model name', 'hardware', 'processor')):
                        candidates.append(line.split(':', 1)[-1].strip())
                        break
        except OSError:
            pass

    return next((normalize_fingerprint_value(item) for item in candidates if normalize_fingerprint_value(item)), '')


def get_disk_fingerprint():
    system = platform.system().lower()
    candidates = []

    if system == 'windows':
        candidates.extend([
            first_useful_line(
                run_fingerprint_command(['wmic', 'diskdrive', 'get', 'SerialNumber']),
                ignored_prefixes=('SerialNumber',)
            ),
            first_useful_line(
                run_fingerprint_command([
                    'powershell',
                    '-NoProfile',
                    '-Command',
                    "(Get-CimInstance Win32_PhysicalMedia | Select-Object -First 1 -ExpandProperty SerialNumber)"
                ]),
                ignored_prefixes=('SerialNumber',)
            ),
            run_fingerprint_command(['cmd', '/c', 'vol', os.environ.get('SystemDrive', 'C:')])
        ])
    elif system == 'darwin':
        ioreg_output = run_fingerprint_command(['ioreg', '-rd1', '-c', 'IOPlatformExpertDevice'])
        candidates.extend([
            extract_quoted_fingerprint_value(ioreg_output, 'IOPlatformSerialNumber'),
            extract_quoted_fingerprint_value(ioreg_output, 'IOPlatformUUID'),
            run_fingerprint_command(['diskutil', 'info', '/'])
        ])
    elif system == 'linux':
        candidates.extend([
            first_useful_line(
                run_fingerprint_command(['lsblk', '-ndo', 'SERIAL']),
                ignored_prefixes=('SERIAL',)
            )
        ])
        for path in ('/etc/machine-id', '/var/lib/dbus/machine-id'):
            try:
                with open(path, 'r', encoding='utf-8', errors='ignore') as f:
                    candidates.append(f.read().strip())
            except OSError:
                pass

    return next((normalize_fingerprint_value(item) for item in candidates if normalize_fingerprint_value(item)), '')


def get_machine_fingerprint_parts():
    global MACHINE_FINGERPRINT_CACHE
    if MACHINE_FINGERPRINT_CACHE:
        return dict(MACHINE_FINGERPRINT_CACHE)

    try:
        username = getpass.getuser()
    except Exception:
        username = ''

    parts = {
        'version': MACHINE_CODE_VERSION,
        'system': platform.system(),
        'system_release': platform.release(),
        'machine': platform.machine(),
        'hostname': platform.node(),
        'network_node': str(uuid.getnode()),
        'cpu': get_cpu_fingerprint(),
        'disk': get_disk_fingerprint(),
        'username_hash': hash_fingerprint_value(username)
    }
    MACHINE_FINGERPRINT_CACHE = {
        key: normalize_fingerprint_value(value)
        for key, value in parts.items()
        if normalize_fingerprint_value(value)
    }
    return dict(MACHINE_FINGERPRINT_CACHE)


def get_machine_code():
    fingerprint_parts = get_machine_fingerprint_parts()
    raw = json.dumps(fingerprint_parts, ensure_ascii=False, sort_keys=True, separators=(',', ':'))
    digest = hashlib.sha256(raw.encode('utf-8')).hexdigest().upper()
    return '-'.join([digest[i:i + 8] for i in range(0, 32, 8)])


def normalize_license_text(value, default=''):
    return str(value if value is not None else default).strip()


def parse_license_int(value, default=0):
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def format_license_time(value):
    if isinstance(value, datetime):
        return value.strftime('%Y-%m-%d %H:%M:%S')
    return normalize_license_text(value)


def get_current_usage_period(now=None):
    now = now or datetime.now()
    return now.strftime('%Y-%m')


def get_month_start(now=None):
    now = now or datetime.now()
    return datetime(now.year, now.month, 1, 0, 0, 0)


def get_next_month_start(now=None):
    month_start = get_month_start(now)
    if month_start.month == 12:
        return datetime(month_start.year + 1, 1, 1, 0, 0, 0)
    return datetime(month_start.year, month_start.month + 1, 1, 0, 0, 0)


def get_license_signing_payload(license_data):
    return {
        'license_version': normalize_license_text(license_data.get('license_version'), LICENSE_VERSION),
        'license_id': normalize_license_text(license_data.get('license_id')),
        'order_id': normalize_license_text(license_data.get('order_id')),
        'machine_code': normalize_license_text(license_data.get('machine_code')),
        'machine_code_version': normalize_license_text(license_data.get('machine_code_version'), MACHINE_CODE_VERSION),
        'plan_code': normalize_license_text(license_data.get('plan_code'), 'vip_monthly'),
        'plan_name': normalize_license_text(license_data.get('plan_name'), 'VIP 月度授权'),
        'monthly_limit': parse_license_int(license_data.get('monthly_limit'), 0),
        'issued_at': format_license_time(license_data.get('issued_at')),
        'expire_at': format_license_time(license_data.get('expire_at'))
    }


def dump_license_payload(payload):
    return json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(',', ':')).encode('utf-8')


def read_license_public_key_bytes():
    if LICENSE_PUBLIC_KEY_TEXT:
        return LICENSE_PUBLIC_KEY_TEXT.encode('utf-8')
    if os.path.isfile(LICENSE_PUBLIC_KEY_FILE):
        with open(LICENSE_PUBLIC_KEY_FILE, 'rb') as f:
            return f.read()
    return b''


def load_license_public_key():
    if serialization is None:
        raise ValueError('缺少 cryptography 依赖，无法校验新版本授权签名')
    public_key_bytes = read_license_public_key_bytes()
    if not public_key_bytes:
        raise ValueError(f'未配置授权公钥，请设置 APP_LICENSE_PUBLIC_KEY 或提供公钥文件：{LICENSE_PUBLIC_KEY_FILE}')
    return serialization.load_pem_public_key(public_key_bytes)


def verify_license_signature(license_data):
    signature_alg = normalize_license_text(license_data.get('signature_alg'), LICENSE_SIGNATURE_ALG)
    if signature_alg != LICENSE_SIGNATURE_ALG:
        return False, f'暂不支持的授权签名算法：{signature_alg}'
    signature_text = normalize_license_text(license_data.get('signature'))
    if not signature_text:
        return False, '授权文件缺少签名'
    try:
        signature = base64.b64decode(signature_text.encode('utf-8'), validate=True)
        public_key = load_license_public_key()
        public_key.verify(signature, dump_license_payload(get_license_signing_payload(license_data)))
    except InvalidSignature:
        return False, '授权文件签名无效，可能被修改或不是正式授权文件'
    except Exception as exc:
        return False, str(exc)
    return True, ''


def read_license_file():
    if not os.path.isfile(LICENSE_FILE):
        return None
    with open(LICENSE_FILE, 'r', encoding='utf-8') as f:
        return json.load(f)


def write_license_file(license_data):
    os.makedirs(os.path.dirname(LICENSE_FILE), exist_ok=True)
    temp_path = f'{LICENSE_FILE}.tmp'
    with open(temp_path, 'w', encoding='utf-8') as f:
        json.dump(license_data, f, ensure_ascii=False, indent=2)
    os.replace(temp_path, LICENSE_FILE)


def read_license_usage_state():
    if not os.path.isfile(LICENSE_USAGE_FILE):
        return {}
    try:
        with open(LICENSE_USAGE_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def get_usage_state_payload(state):
    return {
        'license_id': normalize_license_text(state.get('license_id')),
        'machine_code': normalize_license_text(state.get('machine_code')),
        'usage_period': normalize_license_text(state.get('usage_period')),
        'monthly_used': parse_license_int(state.get('monthly_used'), 0),
        'last_reset_at': normalize_license_text(state.get('last_reset_at')),
        'next_reset_at': normalize_license_text(state.get('next_reset_at')),
        'last_seen_at': normalize_license_text(state.get('last_seen_at')),
        'updated_at': normalize_license_text(state.get('updated_at'))
    }


def sign_usage_state(state):
    payload = get_usage_state_payload(state)
    text = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(',', ':'))
    salt = f'{get_machine_code()}:{normalize_license_text(state.get("license_id"))}:usage-state-v1'
    return hashlib.sha256(f'{text}:{salt}'.encode('utf-8')).hexdigest()


def write_license_usage_state(state):
    os.makedirs(os.path.dirname(LICENSE_USAGE_FILE), exist_ok=True)
    state = dict(state)
    state['state_signature'] = sign_usage_state(state)
    temp_path = f'{LICENSE_USAGE_FILE}.tmp'
    with open(temp_path, 'w', encoding='utf-8') as f:
        json.dump(state, f, ensure_ascii=False, indent=2)
    os.replace(temp_path, LICENSE_USAGE_FILE)


def get_license_identity(license_data):
    license_id = normalize_license_text(license_data.get('license_id'))
    if license_id:
        return license_id
    payload = get_license_signing_payload(license_data)
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(',', ':'))
    return hashlib.sha256(raw.encode('utf-8')).hexdigest()[:24]


def parse_license_time(value, field_label):
    value = normalize_license_text(value)
    if not value:
        return None
    for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d'):
        try:
            parsed = datetime.strptime(value, fmt)
            if fmt == '%Y-%m-%d':
                return parsed.replace(hour=23, minute=59, second=59)
            return parsed
        except ValueError:
            continue
    raise ValueError(f'{field_label}格式无效，请使用 YYYY-MM-DD 或 YYYY-MM-DD HH:MM:SS')


def parse_license_expire_at(expire_at):
    if not expire_at:
        return None
    return parse_license_time(expire_at, '授权到期时间')


def ensure_license_usage_state(license_data, now=None, persist=True):
    now = now or datetime.now()
    machine_code = get_machine_code()
    license_id = get_license_identity(license_data)
    monthly_limit = parse_license_int(license_data.get('monthly_limit'), 0)
    current_period = get_current_usage_period(now)
    month_start = format_license_time(get_month_start(now))
    next_reset_at = format_license_time(get_next_month_start(now))
    state = read_license_usage_state()
    state_valid = (
        state.get('state_signature')
        and state.get('state_signature') == sign_usage_state(state)
        and normalize_license_text(state.get('license_id')) == license_id
        and normalize_license_text(state.get('machine_code')) == machine_code
    )
    if not state_valid:
        state = {
            'license_id': license_id,
            'machine_code': machine_code,
            'usage_period': current_period,
            'monthly_used': 0,
            'last_reset_at': month_start,
            'next_reset_at': next_reset_at,
            'last_seen_at': format_license_time(now),
            'updated_at': format_license_time(now)
        }
    else:
        try:
            last_seen_at = parse_license_time(state.get('last_seen_at'), '本地授权使用时间')
        except ValueError:
            last_seen_at = None
        if last_seen_at and now < last_seen_at:
            raise ValueError('检测到系统时间早于上次使用时间，请校准电脑时间后重试')
        if normalize_license_text(state.get('usage_period')) != current_period:
            state.update({
                'usage_period': current_period,
                'monthly_used': 0,
                'last_reset_at': month_start,
                'next_reset_at': next_reset_at
            })
        state['monthly_used'] = max(parse_license_int(state.get('monthly_used'), 0), 0)
        state['last_seen_at'] = format_license_time(now)
        state['updated_at'] = format_license_time(now)

    if monthly_limit >= 0:
        state['monthly_used'] = min(parse_license_int(state.get('monthly_used'), 0), monthly_limit)
    if persist:
        write_license_usage_state(state)
    return state


QR_LOADER_FILE = os.path.join(BASE_DIR, 'static', 'js', 'qr-loader.js')
QR_LOADER_EXPECTED_HASH = '4df8a87996a67cc43cbd5d3010e13a54720d4a50b645066a6add721d97e11a4f'


def validate_qr_loader_integrity():
    if not os.path.isfile(QR_LOADER_FILE):
        log_event('二维码文件缺失', level='warning', file=QR_LOADER_FILE)
        return False
    try:
        with open(QR_LOADER_FILE, 'rb') as f:
            content = f.read()
        actual_hash = hashlib.sha256(content).hexdigest()
        if actual_hash != QR_LOADER_EXPECTED_HASH:
            log_event('二维码文件完整性校验失败', level='warning', 
                      expected_hash=QR_LOADER_EXPECTED_HASH, actual_hash=actual_hash)
            return False
        return True
    except Exception as exc:
        log_event('二维码文件校验异常', level='error', error=str(exc))
        return False


def validate_license_data(license_data):
    if not isinstance(license_data, dict):
        return False, '授权文件内容无效'

    machine_code = get_machine_code()
    license_machine_code = normalize_license_text(license_data.get('machine_code'))
    if not license_machine_code or license_machine_code == '*':
        # 正式授权必须绑定单台电脑，不再接受“不限设备”的通配授权
        return False, f'授权文件未绑定电脑，请按当前机器码重新签发授权。当前机器码：{machine_code}'
    if license_machine_code != machine_code:
        return False, f'授权文件不属于当前电脑，当前机器码：{machine_code}'

    if normalize_license_text(license_data.get('license_version'), LICENSE_VERSION) != LICENSE_VERSION:
        return False, f'授权文件版本不支持，请使用 {LICENSE_VERSION} 版本授权'
    if normalize_license_text(license_data.get('machine_code_version'), MACHINE_CODE_VERSION) != MACHINE_CODE_VERSION:
        return False, f'授权机器码版本不匹配，请按新版机器码重新生成授权'

    signature_valid, signature_message = verify_license_signature(license_data)
    if not signature_valid:
        return False, signature_message

    try:
        monthly_limit = int(license_data.get('monthly_limit', 0) or 0)
    except (TypeError, ValueError):
        return False, '月度授权次数格式无效'
    if monthly_limit <= 0:
        return False, '月度授权次数必须大于 0'

    try:
        expire_at = parse_license_expire_at(license_data.get('expire_at', ''))
    except ValueError as exc:
        return False, str(exc)
    if expire_at and datetime.now() > expire_at:
        return False, '授权已过期'

    if not validate_qr_loader_integrity():
        return False, '二维码文件完整性校验失败，请重新获取完整安装包'

    try:
        ensure_license_usage_state(license_data, persist=True)
    except ValueError as exc:
        return False, str(exc)

    return True, ''


def get_trial_signing_payload():
    return {
        'license_version': LICENSE_VERSION,
        'license_id': '',
        'order_id': '',
        'machine_code': '',
        'machine_code_version': MACHINE_CODE_VERSION,
        'plan_code': 'trial',
        'plan_name': '体验授权',
        'monthly_limit': DEFAULT_TRIAL_LIMIT,
        'issued_at': '',
        'expire_at': ''
    }


def verify_trial_license_signature():
    try:
        signature = base64.b64decode(TRIAL_LICENSE_SIGNATURE.encode('utf-8'), validate=True)
        public_key = load_license_public_key()
        public_key.verify(signature, dump_license_payload(get_trial_signing_payload()))
        return True
    except Exception:
        return False


def get_trial_license_data():
    now = datetime.now()
    return {
        'license_version': LICENSE_VERSION,
        'license_id': f'TRIAL-{get_machine_code()}',
        'order_id': '',
        'machine_code': get_machine_code(),
        'machine_code_version': MACHINE_CODE_VERSION,
        'plan_code': 'trial',
        'plan_name': '体验授权',
        'monthly_limit': DEFAULT_TRIAL_LIMIT,
        'issued_at': format_license_time(now),
        'expire_at': '',
        'signature_alg': LICENSE_SIGNATURE_ALG,
        'signature': TRIAL_LICENSE_SIGNATURE
    }


def get_license_status():
    now = datetime.now()
    status = {
        'enabled': is_license_check_enabled(),
        'machine_code': get_machine_code(),
        'machine_code_version': MACHINE_CODE_VERSION,
        'license_version': LICENSE_VERSION,
        'signature_alg': LICENSE_SIGNATURE_ALG,
        'license_file': LICENSE_FILE,
        'usage_file': LICENSE_USAGE_FILE,
        'plan_code': '',
        'license_plan': '',
        'plan_name': '',
        'license_id': '',
        'order_id': '',
        'monthly_limit': None,
        'monthly_used': None,
        'monthly_remaining': None,
        'usage_period': get_current_usage_period(now),
        'last_reset_at': format_license_time(get_month_start(now)),
        'next_reset_at': format_license_time(get_next_month_start(now)),
        'advanced_limit': None,
        'advanced_used': None,
        'advanced_remaining': None,
        'expire_at': '',
        'valid': True,
        'message': '源码开发模式，未启用授权限制'
    }
    if not is_license_check_enabled():
        return status

    status['valid'] = False
    license_data = read_license_file()
    if not license_data:
        if verify_trial_license_signature():
            license_data = get_trial_license_data()
            status['valid'] = True
            status['message'] = '体验授权，基础功能免费使用'
        else:
            status['message'] = '体验授权签名验证失败，请重新获取完整安装包'
            license_data = {}
    else:
        is_valid, message = validate_license_data(license_data)
        status['valid'] = is_valid
        status['message'] = message or '授权有效'

    license_data = license_data or {}
    monthly_limit = parse_license_int(license_data.get('monthly_limit'), 0)
    try:
        usage_state = ensure_license_usage_state(license_data, persist=True)
    except Exception:
        usage_state = {}
    monthly_used = parse_license_int(usage_state.get('monthly_used'), 0)
    monthly_remaining = max(monthly_limit - monthly_used, 0)
    status.update({
        'plan_code': normalize_license_text(license_data.get('plan_code'), 'vip_monthly'),
        'license_plan': normalize_license_text(license_data.get('plan_code'), 'vip_monthly'),
        'plan_name': normalize_license_text(license_data.get('plan_name'), 'VIP 月度授权'),
        'license_id': get_license_identity(license_data),
        'order_id': normalize_license_text(license_data.get('order_id')),
        'monthly_limit': monthly_limit,
        'monthly_used': monthly_used,
        'monthly_remaining': monthly_remaining,
        'usage_period': normalize_license_text(usage_state.get('usage_period'), get_current_usage_period(now)),
        'last_reset_at': normalize_license_text(usage_state.get('last_reset_at'), format_license_time(get_month_start(now))),
        'next_reset_at': normalize_license_text(usage_state.get('next_reset_at'), format_license_time(get_next_month_start(now))),
        'advanced_limit': monthly_limit,
        'advanced_used': monthly_used,
        'advanced_remaining': monthly_remaining,
        'expire_at': license_data.get('expire_at', ''),
    })
    return status


def consume_advanced_license_quota():
    if not is_license_check_enabled():
        return True, '', None

    with LICENSE_LOCK:
        license_data = read_license_file()
        if not license_data:
            if not verify_trial_license_signature():
                return False, '体验授权签名验证失败，请重新获取完整安装包', get_license_status()
            license_data = get_trial_license_data()

        is_valid, message = validate_license_data(license_data)
        if not is_valid and license_data.get('plan_code') != 'trial':
            return False, message, get_license_status()

        now = datetime.now()
        usage_state = ensure_license_usage_state(license_data, now=now, persist=True)
        monthly_limit = parse_license_int(license_data.get('monthly_limit'), 0)
        monthly_used = parse_license_int(usage_state.get('monthly_used'), 0)
        if monthly_used >= monthly_limit:
            return False, '本月增强功能次数已用完，请下月重置或更新授权额度', get_license_status()

        usage_state['monthly_used'] = monthly_used + 1
        usage_state['last_used_at'] = format_license_time(now)
        usage_state['last_seen_at'] = format_license_time(now)
        usage_state['updated_at'] = format_license_time(now)
        write_license_usage_state(usage_state)

        remaining = monthly_limit - usage_state['monthly_used']
        return True, '', {
            'enabled': True,
            'machine_code': get_machine_code(),
            'machine_code_version': MACHINE_CODE_VERSION,
            'license_version': LICENSE_VERSION,
            'signature_alg': LICENSE_SIGNATURE_ALG,
            'plan_code': normalize_license_text(license_data.get('plan_code'), 'vip_monthly'),
            'license_plan': normalize_license_text(license_data.get('plan_code'), 'vip_monthly'),
            'plan_name': normalize_license_text(license_data.get('plan_name'), 'VIP 月度授权'),
            'license_id': get_license_identity(license_data),
            'order_id': normalize_license_text(license_data.get('order_id')),
            'monthly_limit': monthly_limit,
            'monthly_used': usage_state['monthly_used'],
            'monthly_remaining': remaining,
            'usage_period': usage_state.get('usage_period'),
            'last_reset_at': usage_state.get('last_reset_at'),
            'next_reset_at': usage_state.get('next_reset_at'),
            'advanced_limit': monthly_limit,
            'advanced_used': usage_state['monthly_used'],
            'advanced_remaining': remaining,
            'expire_at': license_data.get('expire_at', ''),
            'valid': True,
            'message': '授权有效'
        }


def get_enabled_advanced_feature_labels(data):
    labels = []

    def add_label(label):
        if label and label not in labels:
            labels.append(label)

    if not isinstance(data, dict):
        return labels

    advanced_features = data.get('advanced_features')
    if isinstance(advanced_features, dict):
        if advanced_features.get('formula_retention'):
            add_label('保留公式')
        if advanced_features.get('keep_other_sheets'):
            add_label('保留其他 Sheet')
        if advanced_features.get('alias_config'):
            add_label('字段别名配置')

    if data.get('keep_other_sheets'):
        add_label('保留其他 Sheet')
    if data.get('preserve_formulas') or data.get('formula_columns'):
        add_label('保留公式')

    sheet_configs = data.get('sheet_configs')
    if isinstance(sheet_configs, dict):
        for sheet_config in sheet_configs.values():
            if not isinstance(sheet_config, dict):
                continue
            if sheet_config.get('preserve_formulas') or sheet_config.get('formula_columns'):
                add_label('保留公式')

    return labels


def consume_enabled_advanced_features(data, action_name='增强功能', **context):
    feature_labels = get_enabled_advanced_feature_labels(data)
    if not feature_labels:
        return feature_labels, None

    allowed, message, license_status = consume_advanced_license_quota()
    if not allowed:
        log_event(
            f'{action_name}授权校验失败',
            level='warning',
            advanced_features=feature_labels,
            error=message,
            **context
        )
        raise ValueError(message)

    log_event(
        f'{action_name}授权已扣除',
        advanced_features=feature_labels,
        advanced_remaining=license_status.get('advanced_remaining') if license_status else None,
        **context
    )
    return feature_labels, license_status


def register_download_dir(path):
    if not path:
        return
    with ALLOWED_DOWNLOAD_DIRS_LOCK:
        ALLOWED_DOWNLOAD_DIRS.add(os.path.abspath(path))


def is_allowed_download_dir(path):
    if not path:
        return False
    candidate = os.path.abspath(path)
    output_root = os.path.abspath(OUTPUT_DIR)
    if os.path.commonpath([output_root, candidate]) == output_root:
        return True
    with ALLOWED_DOWNLOAD_DIRS_LOCK:
        return candidate in ALLOWED_DOWNLOAD_DIRS


def get_upload_excel_path(session_id):
    if not session_id:
        return None
    safe_session_id = sanitize_filename(str(session_id))
    session_key = os.path.splitext(safe_session_id)[0] if safe_session_id.lower().endswith('.xlsx') else safe_session_id
    base_match = re.match(r'^(.+?)_\d{8}_\d{6}$', session_key)
    base_name = base_match.group(1) if base_match else session_key
    candidates = []
    candidates.append(os.path.join(UPLOAD_DIR, base_name, f'{session_key}.xlsx'))
    candidates.append(os.path.join(UPLOAD_DIR, session_key, f'{session_key}.xlsx'))
    candidates.append(os.path.join(UPLOAD_DIR, f'{session_key}.xlsx'))
    candidates.append(os.path.join(UPLOAD_DIR, session_key))

    for candidate in candidates:
        if os.path.isfile(candidate) and zipfile.is_zipfile(candidate):
            return candidate
    return None


def find_upload_path(session_id):
    excel_path = get_upload_excel_path(session_id)
    if excel_path:
        return excel_path
    return None


def resolve_upload_filepath(upload_path, excel_file=None):
    if upload_path and os.path.isfile(upload_path):
        filepath = os.path.abspath(upload_path)
        if is_path_within_directory(filepath, UPLOAD_DIR):
            return filepath
        return None
    if upload_path and excel_file:
        filepath = os.path.abspath(os.path.join(upload_path, excel_file))
        if is_path_within_directory(filepath, UPLOAD_DIR):
            return filepath
        return None
    return None


def is_path_within_directory(filepath, directory):
    filepath = os.path.abspath(filepath)
    directory = os.path.abspath(directory)
    return os.path.commonpath([directory, filepath]) == directory


SPLIT_CONFIG_TYPES = {
    'basic': '按分类单 Sheet 拆分',
    'advanced': '按分类多 Sheet 拆分',
    'fixed_rows': '固定行数拆分'
}


def get_default_split_config_name(config_type):
    label = SPLIT_CONFIG_TYPES.get(config_type, '拆分配置')
    return f"{label}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"


def sanitize_config_filename(name):
    safe_name = sanitize_filename(name).strip()
    safe_name = re.sub(r'\s+', ' ', safe_name)
    safe_name = safe_name.strip('. ')
    return (safe_name or '拆分配置')[:120]


def get_split_config_path(config_key):
    if not config_key or '/' in config_key or '\\' in config_key or config_key in {'.', '..'}:
        return None
    safe_key = sanitize_config_filename(config_key)
    if safe_key != config_key:
        return None
    candidate = os.path.abspath(os.path.join(SPLIT_CONFIG_DIR, f"{safe_key}.json"))
    config_root = os.path.abspath(SPLIT_CONFIG_DIR)
    if os.path.commonpath([config_root, candidate]) != config_root:
        return None
    return candidate


def build_unique_split_config_path(name):
    base_name = sanitize_config_filename(name)
    candidate_name = base_name
    index = 2
    while True:
        filepath = get_split_config_path(candidate_name)
        if filepath and not os.path.exists(filepath):
            return candidate_name, filepath
        candidate_name = sanitize_config_filename(f"{base_name}_{index}")
        index += 1


def summarize_split_config(config_data, config_key):
    return {
        'id': config_key,
        'file_name': f"{config_key}.json",
        'internal_id': config_data.get('id') or '',
        'name': config_data.get('name') or config_key,
        'type': config_data.get('type') or '',
        'type_label': SPLIT_CONFIG_TYPES.get(config_data.get('type'), '拆分配置'),
        'created_at': config_data.get('created_at') or '',
        'updated_at': config_data.get('updated_at') or '',
        'source_filename': config_data.get('source_filename') or ''
    }


def read_split_config_file(filepath):
    with open(filepath, 'r', encoding='utf-8') as f:
        return json.load(f)


def list_split_config_items():
    items = []
    for filename in os.listdir(SPLIT_CONFIG_DIR):
        if not filename.endswith('.json'):
            continue
        config_id = filename[:-5]
        filepath = get_split_config_path(config_id)
        if not filepath or not os.path.isfile(filepath):
            continue
        try:
            data = read_split_config_file(filepath)
        except Exception:
            continue
        items.append(summarize_split_config(data, config_id))
    items.sort(key=lambda item: item.get('updated_at') or item.get('created_at') or '', reverse=True)
    return items


def list_excel_files_in_folder(folder_path):
    if not folder_path or not os.path.isdir(folder_path):
        return []

    files = []
    for filename in os.listdir(folder_path):
        if not is_valid_excel_filename(filename):
            continue
        filepath = os.path.join(folder_path, filename)
        if os.path.isfile(filepath) and zipfile.is_zipfile(filepath):
            files.append({
                'filename': filename,
                'path': filepath,
                'size': os.path.getsize(filepath),
                'updated_at': datetime.fromtimestamp(os.path.getmtime(filepath)).strftime('%Y-%m-%d %H:%M:%S')
            })
    files.sort(key=lambda item: item['filename'])
    return files


def extract_zip_excel_files_to_temp(zip_path):
    temp_dir = tempfile.TemporaryDirectory(prefix='merge_zip_')
    used_names = set()
    extracted_count = 0
    try:
        with zipfile.ZipFile(zip_path, 'r') as archive:
            for item in sorted(archive.infolist(), key=lambda info: info.filename):
                if item.is_dir():
                    continue
                raw_name = item.filename.replace('\\', '/')
                if raw_name.startswith('__MACOSX/') or '/__MACOSX/' in raw_name:
                    continue
                basename = os.path.basename(raw_name)
                if not is_valid_excel_filename(basename):
                    continue
                base, ext = os.path.splitext(sanitize_filename(basename))
                candidate = f'{base}{ext}'
                index = 2
                while candidate in used_names:
                    candidate = f'{base}_{index}{ext}'
                    index += 1
                used_names.add(candidate)
                target_path = os.path.join(temp_dir.name, candidate)
                with archive.open(item, 'r') as src, open(target_path, 'wb') as dst:
                    dst.write(src.read())
                if zipfile.is_zipfile(target_path):
                    extracted_count += 1
                else:
                    os.remove(target_path)
                    used_names.discard(candidate)
    except Exception:
        temp_dir.cleanup()
        raise

    if extracted_count == 0:
        temp_dir.cleanup()
        raise ValueError('ZIP 压缩包内没有可用的 .xlsx 文件')
    return temp_dir


def is_zip_merge_source(path):
    return bool(path and os.path.isfile(path) and path.lower().endswith('.zip') and zipfile.is_zipfile(path))


def prepare_merge_source(source_path):
    if os.path.isdir(source_path):
        return source_path, None, 'folder'
    if is_zip_merge_source(source_path):
        temp_dir = extract_zip_excel_files_to_temp(source_path)
        return temp_dir.name, temp_dir, 'zip'
    raise ValueError('路径不存在或不是有效的文件夹/ZIP 文件，请检查路径')


def cleanup_merge_source(temp_source):
    if temp_source:
        temp_source.cleanup()


def mark_workbook_for_formula_recalculation(wb):
    calc = getattr(wb, 'calculation', None)
    if not calc:
        return
    calc.calcMode = 'auto'
    calc.fullCalcOnLoad = True
    calc.forceFullCalc = True
    calc.calcOnSave = True
    calc.calcCompleted = False
    calc.calcId = 0


def is_empty_value(value):
    return value is None or str(value).strip() == ''


def is_number_value(value):
    if isinstance(value, bool) or value is None:
        return False
    if isinstance(value, (int, float)):
        return True
    try:
        float(str(value).strip())
        return True
    except (TypeError, ValueError):
        return False


def get_display_row_values(ws, ws_values, row_idx):
    max_col = ws.max_column
    src_row = None
    value_row = None
    for row in ws.iter_rows(min_row=row_idx, max_row=row_idx, max_col=max_col, values_only=False):
        src_row = list(row)
    for row in ws_values.iter_rows(min_row=row_idx, max_row=row_idx, max_col=max_col, values_only=False):
        value_row = list(row)
    if src_row is None or value_row is None:
        return []
    result = []
    for col_idx in range(max_col):
        src_cell = src_row[col_idx] if col_idx < len(src_row) else None
        value_cell = value_row[col_idx] if col_idx < len(value_row) else None
        result.append(get_display_cell_value(src_cell, value_cell))
    return result


def get_display_row_values_from_rows(src_row, value_row, max_col):
    values = []
    for col_idx in range(max_col):
        src_cell = src_row[col_idx] if col_idx < len(src_row) else None
        value_cell = value_row[col_idx] if col_idx < len(value_row) else None
        src_value = getattr(src_cell, 'value', None)
        value_value = getattr(value_cell, 'value', None)
        if getattr(src_cell, 'data_type', None) == 'f' or is_formula_value(src_value):
            values.append(value_value)
        else:
            values.append(src_value)
    return values


def row_profile(values):
    non_empty = [value for value in values if not is_empty_value(value)]
    numeric_count = sum(1 for value in non_empty if is_number_value(value))
    text_count = len(non_empty) - numeric_count
    unique_count = len({str(value).strip() for value in non_empty})
    return {
        'non_empty': len(non_empty),
        'numeric': numeric_count,
        'text': text_count,
        'unique': unique_count
    }


def detect_header_rows_for_sheet(ws, ws_values, max_scan_rows=10):
    max_row = min(ws.max_row, max_scan_rows)
    if max_row <= 0:
        return 1

    profiles = {}
    rows = {}
    max_col = max(ws.max_column or 0, ws_values.max_column or 0)
    src_rows = ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col or None)
    value_rows = ws_values.iter_rows(min_row=1, max_row=max_row, max_col=max_col or None)
    for row_idx, (src_row, value_row) in enumerate(zip_longest(src_rows, value_rows, fillvalue=()), 1):
        values = get_display_row_values_from_rows(src_row, value_row, max_col)
        rows[row_idx] = values
        profiles[row_idx] = row_profile(values)

    best_row = 1
    best_score = float('-inf')
    for row_idx in range(1, max_row + 1):
        if row_idx not in profiles:
            continue
        profile = profiles[row_idx]
        if profile['non_empty'] == 0:
            continue

        score = 0
        score += profile['non_empty'] * 4
        score += profile['text'] * 3
        score += profile['unique'] * 2
        score -= profile['numeric'] * 3
        score -= (row_idx - 1) * 1.5

        if profile['non_empty'] <= 1 and ws.max_column > 2:
            score -= 18

        previous_sparse_rows = 0
        for prev_row in range(1, row_idx):
            if prev_row not in profiles:
                continue
            if profiles[prev_row]['non_empty'] <= max(1, profile['non_empty'] // 2):
                previous_sparse_rows += 1
        score += min(previous_sparse_rows, 2) * 5

        next_rows = range(row_idx + 1, min(max_row, row_idx + 4) + 1)
        for next_row in next_rows:
            if next_row not in profiles:
                continue
            next_profile = profiles[next_row]
            if next_profile['non_empty'] >= max(1, profile['non_empty'] // 2):
                score += 4
            if next_profile['numeric'] > profile['numeric']:
                score += 3
            if next_profile['text'] < profile['text']:
                score += 1

        if score > best_score:
            best_score = score
            best_row = row_idx

    return max(1, best_row)


def detect_header_rows_by_sheet(wb, wb_values):
    detected = {}
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ws_values = wb_values[sheet_name] if sheet_name in wb_values.sheetnames else wb_values.active
        detected[sheet_name] = detect_header_rows_for_sheet(ws, ws_values)
    return detected


def build_file_metadata(filepath, session_id, filename):
    source_filename = ''
    parent_dir = os.path.dirname(os.path.abspath(filepath))
    if os.path.dirname(parent_dir) == os.path.abspath(UPLOAD_DIR):
        source_filename = os.path.basename(parent_dir)
    if not source_filename:
        session_key = os.path.splitext(str(session_id or filename))[0]
        match = re.match(r'^(.+?)_\d{8}_\d{6}$', session_key)
        source_filename = match.group(1) if match else os.path.splitext(str(filename or ''))[0]

    wb, _ = load_workbook_with_style_fallback(filepath, read_only=True, data_only=False, keep_links=False)
    wb_values, _ = load_workbook_with_style_fallback(filepath, read_only=True, data_only=True, keep_links=False)
    active_sheet = wb.active
    active_sheet_values = wb_values[active_sheet.title] if active_sheet.title in wb_values.sheetnames else wb_values.active
    active_sheet_title = active_sheet.title
    detected_header_rows = detect_header_rows_by_sheet(wb, wb_values)
    active_header_rows = detected_header_rows.get(active_sheet_title, 1)

    headers = []
    max_col = active_sheet.max_column
    
    src_header_row = None
    for row in active_sheet.iter_rows(min_row=active_header_rows, max_row=active_header_rows, max_col=max_col, values_only=False):
        src_header_row = list(row)
    
    value_header_row = None
    for row in active_sheet_values.iter_rows(min_row=active_header_rows, max_row=active_header_rows, max_col=max_col, values_only=False):
        value_header_row = list(row)
    
    for col_idx in range(max_col):
        src_cell = src_header_row[col_idx] if src_header_row and col_idx < len(src_header_row) else None
        value_cell = value_header_row[col_idx] if value_header_row and col_idx < len(value_header_row) else None
        cell_value = get_display_cell_value(src_cell, value_cell)
        headers.append({
            'column': col_idx + 1,
            'letter': get_column_letter(col_idx + 1),
            'value': cell_value if cell_value else f'列{col_idx + 1}'
        })

    total_rows = active_sheet.max_row
    total_columns = active_sheet.max_column
    sheet_names = wb.sheetnames
    close_workbook_safely(wb)
    close_workbook_safely(wb_values)

    return {
        'session_id': session_id,
        'filename': filename,
        'name': source_filename,
        'display_name': source_filename,
        'source_filename': source_filename,
        'headers': headers,
        'column_values': {},
        'total_rows': total_rows,
        'total_columns': total_columns,
        'sheet_names': sheet_names,
        'sheets': sheet_names,
        'file_size': os.path.getsize(filepath),
        'active_sheet_name': active_sheet_title,
        'detected_header_rows': detected_header_rows
    }


def infer_profile_type(type_counts):
    if not type_counts:
        return '空列'
    if len(type_counts) == 1:
        return next(iter(type_counts.keys()))
    return '混合'


def get_profile_value_type(value):
    if value is None:
        return None
    if isinstance(value, bool):
        return '布尔'
    if isinstance(value, (int, float)):
        return '数值'
    if isinstance(value, datetime):
        return '日期时间'
    return '文本'


def format_profile_number(value):
    if value is None:
        return None
    if isinstance(value, int):
        return value
    return round(float(value), 4)


def update_split_job(job_id, **kwargs):
    with SPLIT_JOBS_LOCK:
        job = SPLIT_JOBS.setdefault(job_id, {})
        stage = kwargs.get('stage')
        if stage and stage != job.get('stage'):
            old_stage = job.get('stage')
            stage_start = job.get('stage_start_time')
            if old_stage and stage_start:
                stage_duration = time.time() - stage_start
                stage_timings = job.get('stage_timings', {})
                stage_timings[old_stage] = stage_timings.get(old_stage, 0) + stage_duration
                kwargs['stage_timings'] = stage_timings
            kwargs['stage_start_time'] = time.time()
        job.update(kwargs)
        job['updated_at'] = datetime.now().strftime('%H:%M:%S')


def update_merge_job(job_id, **kwargs):
    if not job_id:
        return
    with MERGE_JOBS_LOCK:
        job = MERGE_JOBS.setdefault(job_id, {})
        stage = kwargs.get('stage')
        if stage and stage != job.get('stage'):
            old_stage = job.get('stage')
            stage_start = job.get('stage_start_time')
            if old_stage and stage_start:
                stage_duration = time.time() - stage_start
                stage_timings = job.get('stage_timings', {})
                stage_timings[old_stage] = stage_timings.get(old_stage, 0) + stage_duration
                kwargs['stage_timings'] = stage_timings
            kwargs['stage_start_time'] = time.time()
        job.update(kwargs)
        job['updated_at'] = datetime.now().strftime('%H:%M:%S')


def is_split_job_cancel_requested(job_id):
    with SPLIT_JOBS_LOCK:
        job = SPLIT_JOBS.get(job_id, {})
        return bool(job.get('cancel_requested'))


class SplitCancelled(Exception):
    pass


def ensure_split_not_cancelled(job_id):
    if is_split_job_cancel_requested(job_id):
        raise SplitCancelled('用户已停止拆分')


def is_merge_job_cancel_requested(job_id):
    with MERGE_JOBS_LOCK:
        job = MERGE_JOBS.get(job_id, {})
        return bool(job.get('cancel_requested'))


class MergeCancelled(Exception):
    pass


def ensure_merge_not_cancelled(job_id):
    if is_merge_job_cancel_requested(job_id):
        raise MergeCancelled('用户已停止合并')


def run_split_job(job_id, data):
    wb = None
    wb_values = None
    try:
        update_split_job(job_id, status='running', stage='正在准备参数', processed=0, total=0, percent=0)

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
        advanced_feature_labels = []
        license_status = None

        if not session_id or not split_column:
            raise ValueError('缺少必要参数')
        log_event('开始执行按分类单 Sheet 拆分任务', job_id=job_id, session_id=session_id, sheet_name=sheet_name, split_column=split_column, header_rows=header_rows)

        ensure_split_not_cancelled(job_id)
        update_split_job(job_id, stage='正在查找缓存文件')
        upload_path = find_upload_path(session_id)
        excel_file = find_excel_file(upload_path)
        if not upload_path or not excel_file:
            raise ValueError('找不到Excel文件')

        filepath = resolve_upload_filepath(upload_path, excel_file)
        excel_base_name = os.path.splitext(excel_file)[0]

        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')

        ensure_split_not_cancelled(job_id)
        update_split_job(job_id, stage='正在读取Excel文件')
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
        advanced_feature_labels, license_status = consume_enabled_advanced_features(
            data,
            '按分类单 Sheet 拆分增强功能',
            job_id=job_id,
            session_id=session_id
        )

        ensure_split_not_cancelled(job_id)
        update_split_job(job_id, stage='正在统计拆分分组')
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
        total_data_rows = sum(len(row_numbers) for row_numbers in groups.values())
        update_split_job(job_id, stage=f'已找到 {total_groups} 个拆分分组，共 {total_data_rows} 行数据', total=total_data_rows, processed=0, percent=0)

        def process_group(group_key, row_numbers):
            ensure_split_not_cancelled(job_id)
            try:
                if keep_other_sheets:
                    new_wb, _ = load_workbook_with_style_fallback(filepath)
                    if target_sheet_title not in new_wb.sheetnames:
                        close_workbook_safely(new_wb)
                        raise ValueError(f'找不到Sheet: {target_sheet_title}')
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
                    new_ws = new_wb.active

                new_ws.title = sanitize_sheet_title(group_key)

                copy_selected_column_widths(ws, new_ws, output_columns)

                for src_row in range(1, header_rows + 1):
                    copy_selected_columns_row(ws, ws_values, new_ws, src_row, src_row, output_columns, preserve_formulas, formula_columns)

                for idx, src_row in enumerate(row_numbers):
                    if idx % 200 == 0:
                        ensure_split_not_cancelled(job_id)
                    dst_row = idx + header_rows + 1
                    copy_selected_columns_row(ws, ws_values, new_ws, src_row, dst_row, output_columns, preserve_formulas, formula_columns)

                copy_selected_merged_cells(ws, new_ws, output_columns)

                for src_row in range(1, header_rows + 1):
                    if ws.row_dimensions[src_row].height:
                        new_ws.row_dimensions[src_row].height = ws.row_dimensions[src_row].height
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

                return {
                    'filename': output_filename,
                    'group_value': group_key,
                    'row_count': len(row_numbers),
                    'output_dir': file_output_path
                }
            except Exception as exc:
                if 'new_wb' in locals():
                    close_workbook_safely(new_wb)
                raise

        results = []
        if total_groups > 1 and not keep_other_sheets:
            import concurrent.futures
            max_workers = min(total_groups, 4)
            processed_rows = 0
            with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
                futures = {executor.submit(process_group, group_key, row_numbers): (group_key, len(row_numbers)) for group_key, row_numbers in groups.items()}
                for future in concurrent.futures.as_completed(futures):
                    group_key, row_count = futures[future]
                    try:
                        result = future.result()
                        processed_rows += row_count
                        results.append(result)
                        update_split_job(
                            job_id,
                            stage=f'已完成：{result["filename"]}',
                            processed=processed_rows,
                            total=total_data_rows,
                            percent=round((processed_rows / total_data_rows) * 100) if total_data_rows else 100
                        )
                    except Exception as exc:
                        processed_rows += row_count
                        update_split_job(
                            job_id,
                            stage=f'处理失败：{group_key}',
                            processed=processed_rows,
                            total=total_data_rows,
                            percent=round((processed_rows / total_data_rows) * 100) if total_data_rows else 100
                        )
                        raise
        else:
            processed_rows = 0
            for index, (group_key, row_numbers) in enumerate(groups.items(), 1):
                ensure_split_not_cancelled(job_id)
                update_split_job(
                    job_id,
                    stage=f'正在生成第 {index}/{total_groups} 个文件',
                    current_group=group_key,
                    current_rows=len(row_numbers),
                    processed=processed_rows,
                    total=total_data_rows,
                    percent=round((processed_rows / total_data_rows) * 100) if total_data_rows else 100
                )
                result = process_group(group_key, row_numbers)
                processed_rows += len(row_numbers)
                results.append(result)
                update_split_job(
                    job_id,
                    stage=f'已完成：{result["filename"]}',
                    processed=processed_rows,
                    total=total_data_rows,
                    percent=round((processed_rows / total_data_rows) * 100) if total_data_rows else 100
                )

        close_workbook_safely(wb)
        wb = None
        if wb_values:
            close_workbook_safely(wb_values)
            wb_values = None

        result = {
            'results': results,
            'session_id': session_id,
            'total': total_groups,
            'processed': len(results),
            'output_folder': relative_output_folder or time_folder,
            'output_dir': output_dir,
            'advanced_features': advanced_feature_labels,
            'license_status': license_status
        }
        update_split_job(job_id, status='done', stage='拆分完成', percent=100, result=result)
        log_event('按分类单 Sheet 拆分任务完成', job_id=job_id, session_id=session_id, total=total_groups, processed=len(results), advanced_features=advanced_feature_labels, output_dir=output_dir)
    except SplitCancelled as e:
        close_workbook_safely(wb)
        close_workbook_safely(wb_values)
        update_split_job(job_id, status='cancelled', stage=str(e), cancel_requested=False)
        log_event('按分类单 Sheet 拆分任务已取消', level='warning', job_id=job_id, reason=str(e))
    except Exception as e:
        log_exception('按分类单 Sheet 拆分任务异常', job_id=job_id, error=str(e))
        close_workbook_safely(wb)
        close_workbook_safely(wb_values)
        update_split_job(job_id, status='error', stage='拆分失败', error=str(e))


def run_fixed_rows_split_job(job_id, data):
    wb = None
    wb_values = None
    out_wb = None
    try:
        update_split_job(job_id, status='running', stage='正在准备固定行数拆分', processed=0, total=0, percent=0)

        session_id = data.get('session_id')
        selected_sheet_names = data.get('sheet_names', [])
        sheet_configs = data.get('sheet_configs', {})
        rows_per_file = int(data.get('rows_per_file') or 0)
        file_suffix = data.get('file_suffix', '')
        output_base_dir = data.get('output_base_dir', '')
        preserve_formulas = bool(data.get('preserve_formulas', False))
        advanced_feature_labels = []
        license_status = None

        if not session_id or not selected_sheet_names:
            raise ValueError('请先选择要固定行数拆分的 Sheet')
        if rows_per_file <= 0:
            raise ValueError('每个文件的数据行数必须大于 0')
        if rows_per_file > 200000:
            raise ValueError('每个文件的数据行数过大，请设置为 200000 以内')
        log_event('开始执行固定行数拆分任务', job_id=job_id, session_id=session_id, sheet_count=len(selected_sheet_names), rows_per_file=rows_per_file)

        ensure_split_not_cancelled(job_id)
        update_split_job(job_id, stage='正在查找缓存文件')
        upload_path = find_upload_path(session_id)
        excel_file = find_excel_file(upload_path)
        if not upload_path or not excel_file:
            raise ValueError('找不到Excel文件')

        filepath = resolve_upload_filepath(upload_path, excel_file)
        base_name = os.path.splitext(excel_file)[0]

        ensure_split_not_cancelled(job_id)
        update_split_job(job_id, stage='正在读取原始 Excel 文件')
        wb, _ = load_workbook_with_style_fallback(filepath)
        wb_values, _ = load_workbook_with_style_fallback(filepath, data_only=True)

        normalized_sheet_names = normalize_sheet_names(selected_sheet_names, wb.sheetnames)
        if not normalized_sheet_names:
            raise ValueError('没有找到可输出的 Sheet')

        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        output_folder = None
        output_dir = None
        if output_base_dir:
            file_output_path = os.path.abspath(output_base_dir)
            output_dir = file_output_path
        else:
            output_folder = build_fixed_rows_output_folder(normalized_sheet_names, rows_per_file, timestamp)
            file_output_path = os.path.join(OUTPUT_DIR, base_name, output_folder)
            output_dir = file_output_path
        os.makedirs(file_output_path, exist_ok=True)
        register_download_dir(file_output_path)

        sheet_runtime_configs = {}
        max_segments = 0
        for sheet_title in normalized_sheet_names:
            ws = wb[sheet_title]
            sheet_config = sheet_configs.get(sheet_title, {}) if isinstance(sheet_configs, dict) else {}
            try:
                header_rows = int(sheet_config.get('header_rows') or 1)
            except (TypeError, ValueError):
                raise ValueError(f'Sheet「{sheet_title}」的表头范围无效')
            header_rows = max(1, min(header_rows, ws.max_row or 1))
            data_start = header_rows + 1
            data_rows = max(ws.max_row - header_rows, 0)
            segment_count = (data_rows + rows_per_file - 1) // rows_per_file if data_rows else 0
            max_segments = max(max_segments, segment_count)
            output_columns = normalize_output_columns(sheet_config.get('output_columns', []), ws.max_column)
            formula_columns = normalize_formula_columns(sheet_config.get('formula_columns', []), ws.max_column)
            sheet_runtime_configs[sheet_title] = {
                'header_rows': header_rows,
                'data_start': data_start,
                'data_rows': data_rows,
                'segment_count': segment_count,
                'output_columns': output_columns,
                'formula_columns': formula_columns
            }

        if max_segments <= 0:
            raise ValueError('所选 Sheet 没有可拆分的数据行')
        advanced_feature_labels, license_status = consume_enabled_advanced_features(
            data,
            '固定行数拆分增强功能',
            job_id=job_id,
            session_id=session_id
        )

        total_data_rows = sum(config['data_rows'] for config in sheet_runtime_configs.values())
        update_split_job(
            job_id,
            stage=f'准备生成 {max_segments} 个固定行数文件，共 {total_data_rows} 行数据',
            processed=0,
            total=total_data_rows,
            percent=0,
            current_group='',
            current_sheet='',
            current_rows=0
        )

        suffix = f"_{sanitize_filename(file_suffix)}" if file_suffix else ""
        sheet_name_part = build_sheet_filename_part(normalized_sheet_names)
        used_filenames = set()
        results = []
        processed_rows = 0

        def process_segment(segment_index):
            ensure_split_not_cancelled(job_id)
            out_wb = None
            try:
                segment_no = segment_index + 1
                segment_label = f'第{segment_no:03d}段'
                data_range_start = segment_index * rows_per_file + 1
                data_range_end = min((segment_index + 1) * rows_per_file, max(config['data_rows'] for config in sheet_runtime_configs.values()))
                data_range_label = f'数据第{data_range_start}-{data_range_end}行'

                out_wb = Workbook()
                out_wb.remove(out_wb.active)
                sheet_results = []
                total_rows_in_file = 0

                for sheet_title in normalized_sheet_names:
                    ensure_split_not_cancelled(job_id)
                    ws = wb[sheet_title]
                    ws_values = wb_values[sheet_title] if sheet_title in wb_values.sheetnames else wb_values.active
                    config = sheet_runtime_configs[sheet_title]
                    header_rows = config['header_rows']
                    output_columns = config['output_columns']
                    formula_columns = config['formula_columns']
                    start_row = config['data_start'] + segment_index * rows_per_file
                    end_row = min(start_row + rows_per_file - 1, ws.max_row)
                    data_row_numbers = list(range(start_row, end_row + 1)) if start_row <= ws.max_row else []

                    new_ws = out_wb.create_sheet(sanitize_sheet_title(sheet_title))
                    copy_selected_column_widths(ws, new_ws, output_columns)

                    row_map = {}
                    for src_row in range(1, header_rows + 1):
                        dst_row = src_row
                        row_map[src_row] = dst_row
                        copy_selected_columns_row(ws, ws_values, new_ws, src_row, dst_row, output_columns, preserve_formulas, formula_columns)
                        copy_row_dimensions(ws, new_ws, src_row, dst_row)

                    for idx, src_row in enumerate(data_row_numbers, 1):
                        if idx % 200 == 0:
                            ensure_split_not_cancelled(job_id)
                        dst_row = header_rows + idx
                        row_map[src_row] = dst_row
                        copy_selected_columns_row(ws, ws_values, new_ws, src_row, dst_row, output_columns, preserve_formulas, formula_columns)
                        copy_row_dimensions(ws, new_ws, src_row, dst_row)

                    copy_selected_merged_cells_by_row_map(ws, new_ws, output_columns, row_map)
                    sheet_results.append({
                        'sheet_name': sheet_title,
                        'row_count': len(data_row_numbers)
                    })
                    total_rows_in_file += len(data_row_numbers)

                output_filename = f"{segment_label}_{data_range_label}_{sheet_name_part}{suffix}.xlsx"
                if output_filename in used_filenames:
                    counter = 2
                    while True:
                        candidate_filename = f"{segment_label}_{data_range_label}_{sheet_name_part}_{counter}{suffix}.xlsx"
                        if candidate_filename not in used_filenames:
                            output_filename = candidate_filename
                            break
                        counter += 1
                used_filenames.add(output_filename)
                output_filepath = os.path.join(file_output_path, output_filename)

                mark_workbook_for_formula_recalculation(out_wb)
                out_wb.save(output_filepath)
                close_workbook_safely(out_wb)
                out_wb = None

                return {
                    'filename': output_filename,
                    'group_value': segment_label,
                    'row_count': total_rows_in_file,
                    'sheet_count': len(normalized_sheet_names),
                    'sheet_names': normalized_sheet_names,
                    'sheet_results': sheet_results,
                    'rows_per_file': rows_per_file
                }
            except Exception as exc:
                if out_wb:
                    close_workbook_safely(out_wb)
                raise

        if max_segments > 1:
            import concurrent.futures
            max_workers = min(max_segments, 4)
            processed_rows = 0
            with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
                futures = {executor.submit(process_segment, segment_index): segment_index for segment_index in range(max_segments)}
                for future in concurrent.futures.as_completed(futures):
                    segment_index = futures[future]
                    try:
                        result = future.result()
                        processed_rows += result['row_count']
                        results.append(result)
                        update_split_job(
                            job_id,
                            stage=f'已完成：{result["filename"]}',
                            processed=processed_rows,
                            total=total_data_rows,
                            percent=round((processed_rows / total_data_rows) * 100) if total_data_rows else 100
                        )
                    except Exception as exc:
                        processed_rows += sum(len(list(range(config['data_start'] + segment_index * rows_per_file, min(config['data_start'] + segment_index * rows_per_file + rows_per_file - 1, wb[sheet_title].max_row) + 1))) if config['data_start'] + segment_index * rows_per_file <= wb[sheet_title].max_row else 0 for sheet_title, config in sheet_runtime_configs.items())
                        update_split_job(
                            job_id,
                            stage=f'处理失败：第{segment_index + 1}段',
                            processed=processed_rows,
                            total=total_data_rows,
                            percent=round((processed_rows / total_data_rows) * 100) if total_data_rows else 100
                        )
                        raise
        else:
            for segment_index in range(max_segments):
                ensure_split_not_cancelled(job_id)
                segment_no = segment_index + 1
                segment_label = f'第{segment_no:03d}段'
                update_split_job(
                    job_id,
                    stage=f'正在生成{segment_label}',
                    current_group=segment_label,
                    current_sheet='',
                    current_rows=0,
                    processed=processed_rows,
                    total=total_data_rows,
                    percent=round((processed_rows / total_data_rows) * 100) if total_data_rows else 100
                )
                result = process_segment(segment_index)
                processed_rows += result['row_count']
                results.append(result)
                update_split_job(
                    job_id,
                    stage=f'已完成：{result["filename"]}',
                    processed=processed_rows,
                    total=total_data_rows,
                    percent=round((processed_rows / total_data_rows) * 100) if total_data_rows else 100
                )

        close_workbook_safely(wb)
        wb = None
        close_workbook_safely(wb_values)
        wb_values = None

        result = {
            'results': results,
            'session_id': session_id,
            'total': max_segments,
            'processed': len(results),
            'output_folder': output_folder,
            'output_dir': output_dir,
            'advanced_features': advanced_feature_labels,
            'license_status': license_status
        }
        update_split_job(
            job_id,
            status='done',
            stage='固定行数拆分完成',
            percent=100,
            current_group='',
            current_sheet='',
            current_rows=0,
            result=result
        )
        log_event('固定行数拆分任务完成', job_id=job_id, session_id=session_id, total=max_segments, processed=len(results), advanced_features=advanced_feature_labels, output_dir=output_dir)
    except SplitCancelled as e:
        close_workbook_safely(out_wb)
        close_workbook_safely(wb)
        close_workbook_safely(wb_values)
        update_split_job(job_id, status='cancelled', stage=str(e), current_group='', current_sheet='', current_rows=0, cancel_requested=False)
        log_event('固定行数拆分任务已取消', level='warning', job_id=job_id, reason=str(e))
    except Exception as e:
        log_exception('固定行数拆分任务异常', job_id=job_id, error=str(e))
        close_workbook_safely(out_wb)
        close_workbook_safely(wb)
        close_workbook_safely(wb_values)
        update_split_job(job_id, status='error', stage='固定行数拆分失败', error=str(e), current_group='', current_sheet='', current_rows=0)


def get_output_base_name(session_id):
    upload_path = find_upload_path(session_id)
    excel_file = find_excel_file(upload_path)
    if excel_file:
        file_base = os.path.splitext(excel_file)[0]
        m = re.match(r'^(.+?)_\d{8}_\d{6}$', file_base)
        return m.group(1) if m else file_base

    m = re.match(r'^(.+?)_\d{8}_\d{6}$', session_id)
    return m.group(1) if m else session_id


def get_output_base_path(session_id):
    base_name = get_output_base_name(session_id)
    base_path = os.path.abspath(os.path.join(OUTPUT_DIR, base_name))
    output_root = os.path.abspath(OUTPUT_DIR)
    if os.path.commonpath([output_root, base_path]) != output_root:
        return None
    return base_path if os.path.isdir(base_path) else None


def find_output_folder(session_id, output_folder=None):
    base_path = get_output_base_path(session_id)
    if not base_path:
        return None

    if output_folder:
        candidate = os.path.abspath(os.path.join(base_path, output_folder))
        if os.path.commonpath([base_path, candidate]) == base_path and os.path.isdir(candidate):
            return candidate
        return None

    folders = [
        os.path.join(base_path, item)
        for item in os.listdir(base_path)
        if os.path.isdir(os.path.join(base_path, item))
    ]
    if not folders:
        return None
    return max(folders, key=os.path.getmtime)


def get_cell_style(ws_source, row_idx, col_idx):
    cell = ws_source.cell(row=row_idx, column=col_idx)
    return {
        'font': copy.copy(cell.font) if cell.font else None,
        'fill': copy.copy(cell.fill) if cell.fill else None,
        'border': copy.copy(cell.border) if cell.border else None,
        'alignment': copy.copy(cell.alignment) if cell.alignment else None,
        'number_format': cell.number_format,
        'protection': copy.copy(cell.protection) if cell.protection else None,
    }


def apply_style(cell, style):
    if style['font']:
        cell.font = style['font']
    if style['fill']:
        cell.fill = style['fill']
    if style['border']:
        cell.border = style['border']
    if style['alignment']:
        cell.alignment = style['alignment']
    if style['number_format']:
        cell.number_format = style['number_format']
    if style['protection']:
        cell.protection = style['protection']


def get_path_leaf_name(path_text, fallback='合并结果'):
    """Extract the last folder/file name from macOS, Linux, or Windows-style paths."""
    raw = str(path_text or '').strip().strip('"').strip("'")
    raw = raw.rstrip('/\\')
    if not raw:
        return fallback
    parts = [part for part in re.split(r'[\\/]+', raw) if part]
    leaf = parts[-1] if parts else raw
    safe_leaf = sanitize_filename(leaf).strip(' ._')
    return safe_leaf or fallback


def get_merge_source_name(path_text):
    source_name = get_path_leaf_name(path_text, '多表合并')
    if source_name.lower().endswith('.zip'):
        source_name = source_name[:-4].strip(' ._')
    return sanitize_filename(source_name).strip(' ._') or '多表合并'


def build_sheet_filename_part(sheet_names, max_length=80):
    safe_names = [sanitize_filename(name).strip() for name in sheet_names]
    sheet_part = '+'.join(name for name in safe_names if name)
    if not sheet_part:
        return '多Sheet'
    return sheet_part[:max_length].rstrip(' _+') or '多Sheet'


def build_multi_sheet_output_folder(sheet_names, timestamp):
    sheet_part = build_sheet_filename_part(sheet_names, max_length=60)
    return sanitize_filename(f"{sheet_part}_拆分结果_{timestamp}")


def build_fixed_rows_output_folder(sheet_names, rows_per_file, timestamp):
    sheet_part = build_sheet_filename_part(sheet_names, max_length=60)
    return sanitize_filename(f"{sheet_part}_固定行数拆分_每份{rows_per_file}行_{timestamp}")


def normalize_split_output_path_mode(mode):
    return mode if mode in {'by_file_time', 'by_category_time'} else 'by_file_time'


def get_split_category_folder_name(category_name, fallback='分类字段'):
    cleaned = sanitize_filename(str(category_name or '').strip())
    return cleaned or fallback


def get_split_source_base_name(filename_or_path):
    raw_name = os.path.basename(str(filename_or_path or ''))
    base_name = os.path.splitext(raw_name)[0]
    match = re.match(r'^(.+?)_\d{8}_\d{6}$', base_name)
    source_name = match.group(1) if match else base_name
    return sanitize_filename(source_name) or '原文件'


def get_split_archive_root(output_base_dir='', source_base_name='', archive_root_name='分类拆分'):
    source_folder = get_split_source_base_name(source_base_name)
    category_folder = get_split_category_folder_name(archive_root_name, fallback='分类字段')
    if output_base_dir:
        return os.path.join(os.path.abspath(output_base_dir), category_folder)
    return os.path.join(OUTPUT_DIR, source_folder, category_folder)


def build_split_result_filename(sheet_names, group_value, file_suffix=''):
    if isinstance(sheet_names, str):
        sheet_names = [sheet_names]
    sheet_part = build_sheet_filename_part(sheet_names, max_length=80)
    safe_group = sanitize_filename(str(group_value or '').strip()) or '空白'
    suffix = f"_{sanitize_filename(file_suffix)}" if file_suffix else ""
    return sanitize_filename(f"{sheet_part}_{safe_group}{suffix}.xlsx")


def build_category_split_output_path(base_name, default_folder_name, _timestamp, output_base_dir='', output_path_mode='by_file_time', _category_name='', archive_root_name='分类拆分', group_value=''):
    _ = (_timestamp, _category_name)  # Kept for backwards-compatible call sites.
    mode = normalize_split_output_path_mode(output_path_mode)
    source_base_name = get_split_source_base_name(base_name)
    if output_base_dir:
        output_root = os.path.abspath(output_base_dir)
        if mode == 'by_category_time':
            category_root = get_split_archive_root(output_base_dir, source_base_name, archive_root_name)
            if not group_value:
                return category_root, None, None
            group_folder = get_split_category_folder_name(group_value, fallback='未命名分类')
            return os.path.join(category_root, group_folder), None, None
        return output_root, None, None

    if mode == 'by_category_time':
        output_root = get_split_archive_root('', source_base_name, archive_root_name)
        if not group_value:
            return output_root, None, None
        group_folder = get_split_category_folder_name(group_value, fallback='未命名分类')
        return os.path.join(output_root, group_folder), None, None

    output_folder = default_folder_name
    return os.path.join(OUTPUT_DIR, source_base_name, output_folder), output_folder, None


def get_formula_text(src_cell):
    if is_formula_value(src_cell.value):
        formula_text = getattr(src_cell.value, 'text', None)
        if formula_text:
            formula_text = str(formula_text)
            return formula_text if formula_text.startswith('=') else f'={formula_text}'
    if src_cell.data_type == 'f' and src_cell.value:
        formula_text = str(src_cell.value)
        return formula_text if formula_text.startswith('=') else f'={formula_text}'
    return None


def is_unreliable_formula_cache(value):
    if value is None:
        return True
    if isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return value == 0
    return str(value).strip() in ('', '0')


def get_output_cell_value(src_cell, value_cell, preserve_formulas, fallback_formula_if_unreliable=False):
    formula_text = get_formula_text(src_cell)
    if formula_text:
        if preserve_formulas:
            return formula_text
        cached_value = value_cell.value
        if fallback_formula_if_unreliable and is_unreliable_formula_cache(cached_value):
            return formula_text
        return cached_value
    return src_cell.value


CELL_REF_RE = re.compile(r'(?<![A-Za-z0-9_])((?:\'[^\']+\'|[A-Za-z_][\w .]*)!)?(\$?[A-Z]{1,3})(\$?)(\d+)')


def translate_formula_rows(formula, row_delta):
    if not row_delta or not isinstance(formula, str) or not formula.startswith('='):
        return formula

    parts = formula.split('"')
    for idx in range(0, len(parts), 2):
        def replace_ref(match):
            sheet_prefix, col_ref, row_abs, row_num = match.groups()
            if row_abs:
                return match.group(0)
            new_row = max(1, int(row_num) + row_delta)
            return f"{sheet_prefix or ''}{col_ref}{row_abs}{new_row}"

        parts[idx] = CELL_REF_RE.sub(replace_ref, parts[idx])
    return '"'.join(parts)


def normalize_output_columns(output_columns, max_column):
    if not output_columns:
        return list(range(1, max_column + 1))

    return normalize_column_list(output_columns, max_column) or list(range(1, max_column + 1))


def normalize_formula_columns(formula_columns, max_column):
    return set(normalize_column_list(formula_columns, max_column))


def normalize_column_list(columns, max_column):
    normalized = []
    for col in columns or []:
        try:
            col_num = int(col)
        except (TypeError, ValueError):
            continue
        if 1 <= col_num <= max_column and col_num not in normalized:
            normalized.append(col_num)

    return normalized


def normalize_sheet_names(sheet_names, available_sheet_names, excluded_sheet_names=None):
    excluded = set(excluded_sheet_names or [])
    normalized = []
    available = set(available_sheet_names or [])
    for sheet_name in sheet_names or []:
        if sheet_name in available and sheet_name not in excluded and sheet_name not in normalized:
            normalized.append(sheet_name)
    return normalized


def prune_workbook_sheets(workbook, keep_sheet_names):
    keep_names = set(keep_sheet_names or [])
    for sheet_name in list(workbook.sheetnames):
        if sheet_name not in keep_names and len(workbook.sheetnames) > 1:
            workbook.remove(workbook[sheet_name])


def get_merge_fallback_font():
    return Font(name=MERGE_FALLBACK_FONT_NAME, size=MERGE_FALLBACK_FONT_SIZE)


def get_merge_fallback_alignment():
    return MERGE_FALLBACK_ALIGNMENT_WRAP


def apply_merge_fallback_font(cell):
    cell.font = get_merge_fallback_font()
    cell.alignment = get_merge_fallback_alignment()


def copy_cell_to_output(src_cell, value_cell, dst_cell, preserve_formulas, row_delta=0, fallback_formula_if_unreliable=False, copy_styles=True):
    output_value = get_output_cell_value(src_cell, value_cell, preserve_formulas, fallback_formula_if_unreliable)
    if (src_cell.data_type == 'f' or is_formula_value(src_cell.value)) and isinstance(output_value, str) and output_value.startswith('='):
        output_value = translate_formula_rows(output_value, row_delta)
    dst_cell.value = output_value
    if not copy_styles:
        apply_merge_fallback_font(dst_cell)
        return
    try:
        if src_cell.number_format:
            dst_cell.number_format = src_cell.number_format
        if src_cell.font:
            dst_cell.font = copy.copy(src_cell.font)
        if src_cell.fill:
            dst_cell.fill = copy.copy(src_cell.fill)
        if src_cell.border:
            dst_cell.border = copy.copy(src_cell.border)
        if src_cell.alignment:
            dst_cell.alignment = copy.copy(src_cell.alignment)
        if src_cell.protection:
            dst_cell.protection = copy.copy(src_cell.protection)
    except (IndexError, TypeError, ValueError, AttributeError):
        return


def copy_selected_columns_row(ws, ws_values, new_ws, src_row, dst_row, output_columns, preserve_formulas, formula_columns=None):
    formula_columns = formula_columns or set()
    row_delta = dst_row - src_row
    for dst_col, src_col in enumerate(output_columns, 1):
        src_cell = ws.cell(row=src_row, column=src_col)
        value_cell = ws_values.cell(row=src_row, column=src_col)
        dst_cell = new_ws.cell(row=dst_row, column=dst_col)
        copy_cell_to_output(src_cell, value_cell, dst_cell, preserve_formulas or src_col in formula_columns, row_delta)


def copy_selected_column_widths(ws, new_ws, output_columns):
    for dst_col, src_col in enumerate(output_columns, 1):
        src_letter = get_column_letter(src_col)
        dst_letter = get_column_letter(dst_col)
        if ws.column_dimensions[src_letter].width:
            new_ws.column_dimensions[dst_letter].width = ws.column_dimensions[src_letter].width


def copy_selected_merged_cells(ws, new_ws, output_columns):
    col_map = {src_col: dst_col for dst_col, src_col in enumerate(output_columns, 1)}
    for merged_range in ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        source_cols = list(range(min_col, max_col + 1))
        if not all(col in col_map for col in source_cols):
            continue
        new_ws.merge_cells(
            start_row=min_row,
            start_column=col_map[min_col],
            end_row=max_row,
            end_column=col_map[max_col]
        )


def copy_selected_merged_cells_by_row_map(ws, new_ws, output_columns, row_map):
    col_map = {src_col: dst_col for dst_col, src_col in enumerate(output_columns, 1)}
    for merged_range in ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        source_cols = list(range(min_col, max_col + 1))
        source_rows = list(range(min_row, max_row + 1))
        if not all(col in col_map for col in source_cols):
            continue
        if not all(row in row_map for row in source_rows):
            continue
        mapped_rows = [row_map[row] for row in source_rows]
        new_ws.merge_cells(
            start_row=min(mapped_rows),
            start_column=col_map[min_col],
            end_row=max(mapped_rows),
            end_column=col_map[max_col]
        )


def clear_worksheet(ws):
    if ws.max_row:
        ws.delete_rows(1, ws.max_row)
    if ws.max_column:
        ws.delete_cols(1, ws.max_column)


def copy_row_dimensions(src_ws, dst_ws, src_row, dst_row):
    if src_ws.row_dimensions[src_row].height:
        dst_ws.row_dimensions[dst_row].height = src_ws.row_dimensions[src_row].height


def copy_header_merged_cells(src_ws, dst_ws, header_start_row, header_end_row, dst_start_row=1):
    for merged_range in src_ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        if header_start_row <= min_row and max_row <= header_end_row:
            row_offset = dst_start_row - header_start_row
            dst_min_row = min_row + row_offset
            dst_max_row = max_row + row_offset
            
            dst_ws.merge_cells(
                start_row=dst_min_row,
                start_column=min_col,
                end_row=dst_max_row,
                end_column=max_col
            )
            
            src_top_left = src_ws.cell(row=min_row, column=min_col)
            for row in range(dst_min_row, dst_max_row + 1):
                for col in range(min_col, max_col + 1):
                    dst_cell = dst_ws.cell(row=row, column=col)
                    try:
                        if src_top_left.number_format:
                            dst_cell.number_format = src_top_left.number_format
                        if src_top_left.font:
                            dst_cell.font = copy.copy(src_top_left.font)
                        else:
                            dst_cell.font = get_merge_fallback_font()
                        if src_top_left.fill:
                            dst_cell.fill = copy.copy(src_top_left.fill)
                        if src_top_left.border:
                            dst_cell.border = copy.copy(src_top_left.border)
                        if src_top_left.alignment:
                            dst_cell.alignment = copy.copy(src_top_left.alignment)
                        else:
                            dst_cell.alignment = get_merge_fallback_alignment()
                        if src_top_left.protection:
                            dst_cell.protection = copy.copy(src_top_left.protection)
                    except (IndexError, TypeError, ValueError, AttributeError):
                        dst_cell.font = get_merge_fallback_font()
                        dst_cell.alignment = get_merge_fallback_alignment()


def create_unique_sheet(workbook, title):
    base_title = sanitize_sheet_title(title or '合并结果')
    candidate = base_title
    index = 2
    while candidate in workbook.sheetnames:
        suffix = f"_{index}"
        candidate = sanitize_sheet_title(base_title[:31 - len(suffix)] + suffix)
        index += 1
    return workbook.create_sheet(candidate)


def detect_merge_header_range(ws, ws_values, max_scan_rows=8, max_header_rows=3):
    max_scan = min(max_scan_rows, ws.max_row)
    if max_scan <= 0:
        return 1, 1

    max_col = ws.max_column
    all_rows_data = []
    for row_idx in range(1, max_scan + 2):
        row_data = []
        for cell in ws_values.iter_rows(min_row=row_idx, max_row=row_idx, max_col=max_col, values_only=True):
            row_data.extend(cell)
        all_rows_data.append(row_data)

    def profile(rows):
        values = []
        blank_rows = 0
        for row_idx in rows:
            if row_idx < 1 or row_idx > len(all_rows_data):
                continue
            row_values = all_rows_data[row_idx - 1]
            row_non_empty = [value for value in row_values if not is_empty_value(value)]
            if not row_non_empty:
                blank_rows += 1
            values.extend(row_non_empty)
        numeric_count = sum(1 for value in values if isinstance(value, (int, float)) and not isinstance(value, bool))
        return len(values), numeric_count, blank_rows

    first_non_empty = 1
    for row in range(1, max_scan + 1):
        non_empty, _, _ = profile([row])
        if non_empty:
            first_non_empty = row
            break

    best_start = first_non_empty
    best_end = first_non_empty
    best_score = -1
    max_start = min(max_scan, first_non_empty + 3)
    for start in range(first_non_empty, max_start + 1):
        for end in range(start, min(max_scan, start + max_header_rows - 1) + 1):
            if end >= ws.max_row:
                continue
            header_non_empty, header_numeric, blank_rows = profile(range(start, end + 1))
            data_non_empty, data_numeric, _ = profile([end + 1])
            if header_non_empty == 0 or data_non_empty == 0:
                continue

            score = data_non_empty * 3 + data_numeric * 2
            score += min(header_non_empty, data_non_empty) * 1.5
            score -= header_numeric * 1.2
            score -= blank_rows * 3

            merged_ranges = getattr(getattr(ws, 'merged_cells', None), 'ranges', [])
            for merged_range in merged_ranges:
                _, min_row, _, max_row = range_boundaries(str(merged_range))
                if start <= min_row <= end:
                    score += min(max_row, end) - min_row + 1

            if score > best_score:
                best_score = score
                best_start = start
                best_end = end

    return max(1, best_start), max(best_start, best_end)


def detect_merge_header_rows(ws, ws_values, max_header_rows=3):
    _, end_row = detect_merge_header_range(ws, ws_values, max_header_rows=max_header_rows)
    return end_row


def normalize_merge_sort_name(value):
    return str(value or '').strip().lower()


def resolve_merge_sort_column(sort_column, ws, ws_values, header_start_row, header_end_row):
    sort_text = str(sort_column or '').strip()
    if not sort_text:
        return None

    if sort_text.isdigit():
        col_index = int(sort_text)
        return col_index if 1 <= col_index <= ws.max_column else None

    if re.fullmatch(r'[A-Za-z]{1,3}', sort_text):
        try:
            col_index = column_index_from_string(sort_text.upper())
        except ValueError:
            return None
        return col_index if 1 <= col_index <= ws.max_column else None

    target = normalize_merge_sort_name(sort_text)
    header_start_row = min(max(int(header_start_row or 1), 1), ws.max_row)
    header_end_row = min(max(int(header_end_row or header_start_row), header_start_row), ws.max_row)
    
    max_col = ws.max_column
    
    formula_header_data = []
    for row in ws.iter_rows(min_row=header_start_row, max_row=header_end_row, max_col=max_col, values_only=False):
        formula_header_data.append(list(row))
    
    value_header_data = []
    for row in ws_values.iter_rows(min_row=header_start_row, max_row=header_end_row, max_col=max_col, values_only=False):
        value_header_data.append(list(row))
    
    for row_idx in range(len(formula_header_data) - 1, -1, -1):
        for col in range(max_col):
            src_cell = formula_header_data[row_idx][col] if col < len(formula_header_data[row_idx]) else None
            value_cell = value_header_data[row_idx][col] if col < len(value_header_data[row_idx]) else None
            display_value = get_display_cell_value(src_cell, value_cell)
            if normalize_merge_sort_name(display_value) == target:
                return col + 1

    return None


def build_merge_cell_snapshot(src_cell, value_cell, preserve_formulas, copy_styles=True):
    output_value = get_output_cell_value(src_cell, value_cell, preserve_formulas, False)
    should_translate = (
        (src_cell.data_type == 'f' or is_formula_value(src_cell.value))
        and isinstance(output_value, str)
        and output_value.startswith('=')
    )
    style_data = {
        'number_format': None,
        'font': None,
        'fill': None,
        'border': None,
        'alignment': None,
        'protection': None
    }
    if copy_styles:
        try:
            style_data = {
                'number_format': src_cell.number_format,
                'font': copy.copy(src_cell.font) if src_cell.font else None,
                'fill': copy.copy(src_cell.fill) if src_cell.fill else None,
                'border': copy.copy(src_cell.border) if src_cell.border else None,
                'alignment': copy.copy(src_cell.alignment) if src_cell.alignment else None,
                'protection': copy.copy(src_cell.protection) if src_cell.protection else None
            }
        except (IndexError, TypeError, ValueError, AttributeError):
            style_data['font'] = get_merge_fallback_font()
            style_data['alignment'] = get_merge_fallback_alignment()
    else:
        style_data['font'] = get_merge_fallback_font()
        style_data['alignment'] = get_merge_fallback_alignment()
    return {
        'value': output_value,
        'source_row': src_cell.row,
        'translate_formula': should_translate,
        **style_data
    }


def write_merge_cell_snapshot(snapshot, dst_cell, dst_row):
    output_value = snapshot['value']
    if snapshot['translate_formula']:
        output_value = translate_formula_rows(output_value, dst_row - snapshot['source_row'])
    dst_cell.value = output_value
    if snapshot['number_format']:
        dst_cell.number_format = snapshot['number_format']
    if snapshot['font']:
        dst_cell.font = copy.copy(snapshot['font'])
    if snapshot['fill']:
        dst_cell.fill = copy.copy(snapshot['fill'])
    if snapshot['border']:
        dst_cell.border = copy.copy(snapshot['border'])
    if snapshot['alignment']:
        dst_cell.alignment = copy.copy(snapshot['alignment'])
    if snapshot['protection']:
        dst_cell.protection = copy.copy(snapshot['protection'])


def normalize_merge_sort_value(value):
    if value is None or str(value).strip() == '':
        return (1, 0, '')
    if isinstance(value, bool):
        return (0, 0, int(value))
    if isinstance(value, (int, float)):
        return (0, 0, float(value))
    text = str(value).strip()
    try:
        return (0, 0, float(text.replace(',', '')))
    except ValueError:
        return (0, 1, text.lower())


def parse_merge_header_rows_override(value):
    try:
        parsed = int(value)
    except (TypeError, ValueError):
        return None
    return parsed if 1 <= parsed <= 20 else None


def sorted_merge_rows(rows, descending=False):
    rows_with_sort_value = [item for item in rows if normalize_merge_sort_value(item['sort_value'])[0] == 0]
    rows_without_sort_value = [item for item in rows if normalize_merge_sort_value(item['sort_value'])[0] != 0]
    rows_with_sort_value.sort(key=lambda item: normalize_merge_sort_value(item['sort_value']), reverse=descending)
    return rows_with_sort_value + rows_without_sort_value


def get_merge_sheet(wb, sheet_name):
    if sheet_name and sheet_name in wb.sheetnames:
        return wb[sheet_name]
    if sheet_name:
        return None
    return wb.active



def get_merge_sort_columns(ws, ws_values, header_start_row, header_end_row):
    header_start_row = min(max(int(header_start_row or 1), 1), ws.max_row)
    header_end_row = min(max(int(header_end_row or header_start_row), header_start_row), ws.max_row)
    
    max_col = ws.max_column
    
    formula_header_data = []
    for row in ws.iter_rows(min_row=header_start_row, max_row=header_end_row, max_col=max_col, values_only=False):
        formula_header_data.append(list(row))
    
    value_header_data = []
    for row in ws_values.iter_rows(min_row=header_start_row, max_row=header_end_row, max_col=max_col, values_only=False):
        value_header_data.append(list(row))
    
    columns = []
    for col in range(max_col):
        display_value = None
        for row_idx in range(len(formula_header_data) - 1, -1, -1):
            src_cell = formula_header_data[row_idx][col] if col < len(formula_header_data[row_idx]) else None
            value_cell = value_header_data[row_idx][col] if col < len(value_header_data[row_idx]) else None
            current_value = get_display_cell_value(src_cell, value_cell)
            if not is_empty_value(current_value):
                display_value = current_value
                break
        letter = get_column_letter(col + 1)
        name = str(display_value).strip() if not is_empty_value(display_value) else f'{letter}列'
        columns.append({
            'index': col + 1,
            'letter': letter,
            'name': name
        })
    return columns

def build_merge_folder_result(data, job_id=None):
    ensure_merge_not_cancelled(job_id)
    update_merge_job(job_id, status='running', stage='正在准备合并参数', processed=0, total=0, percent=0)
    source_path = os.path.abspath(os.path.expanduser((data.get('folder_path') or '').strip()))
    sheet_name = (data.get('sheet_name') or '').strip()
    selected_sheet_names = [str(name).strip() for name in (data.get('sheet_names') or []) if str(name).strip()]
    if not selected_sheet_names and sheet_name:
        selected_sheet_names = [sheet_name]
    if not selected_sheet_names:
        selected_sheet_names = [None]
    preserve_formulas = bool(data.get('preserve_formulas', False))
    sheet_configs = data.get('sheet_configs') or {}
    sort_column_input = str(data.get('sort_column') or '').strip()
    sort_descending = str(data.get('sort_order') or 'asc').lower() == 'desc'
    requested_output_dir = (data.get('output_dir') or '').strip()
    source_name = get_merge_source_name(source_path)
    if requested_output_dir:
        output_dir = os.path.abspath(os.path.expanduser(requested_output_dir))
    else:
        output_dir = os.path.join(OUTPUT_DIR, source_name)
    output_filename = sanitize_filename((data.get('output_filename') or '').strip() or f"{source_name}_多表合并_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")

    if not output_filename.lower().endswith('.xlsx'):
        output_filename += '.xlsx'
    temp_source = None
    folder_path, temp_source, source_type = prepare_merge_source(source_path)

    files = list_excel_files_in_folder(folder_path)
    selected_filenames = data.get('filenames') or []
    if selected_filenames:
        selected_set = set(str(name) for name in selected_filenames)
        file_by_name = {item['filename']: item for item in files if item['filename'] in selected_set}
        files = [file_by_name[name] for name in selected_filenames if name in file_by_name]
    if not files:
        cleanup_merge_source(temp_source)
        raise ValueError('没有选择可合并的 .xlsx 文件')
    advanced_feature_labels, license_status = consume_enabled_advanced_features(
        data,
        '多表合并增强功能',
        job_id=job_id,
        folder_path=source_path,
        file_count=len(files)
    )

    os.makedirs(output_dir, exist_ok=True)
    register_download_dir(output_dir)
    output_filepath = os.path.join(output_dir, output_filename)
    sort_work = 0
    for target_sheet_name in selected_sheet_names:
        sheet_config = sheet_configs.get(target_sheet_name or '') if isinstance(sheet_configs, dict) else {}
        if not isinstance(sheet_config, dict):
            sheet_config = {}
        if str(sheet_config.get('sort_column') or sort_column_input).strip():
            sort_work += 1
    save_work = 1
    total_work = max(len(selected_sheet_names) * len(files) + sort_work + save_work, 1)
    file_total_work = len(selected_sheet_names) * len(files)
    file_processed_work = 0
    processed_work = 0
    update_merge_job(
        job_id,
        stage=f'准备合并 {len(files)} 个文件、{len(selected_sheet_names)} 个 Sheet',
        processed=0,
        total=total_work,
        file_processed=0,
        file_total=file_total_work,
        percent=2
    )

    out_wb = Workbook()
    default_ws = out_wb.active
    merged_files = []
    skipped_files = []
    max_output_col = 0
    total_data_rows = 0
    sorted_sheet_names = set()
    out_wb_closed = False

    def close_out_workbook():
        nonlocal out_wb_closed
        if not out_wb_closed:
            out_wb.close()
            out_wb_closed = True

    def ensure_merge_output_not_cancelled():
        try:
            ensure_merge_not_cancelled(job_id)
        except Exception:
            close_out_workbook()
            raise

    for target_sheet_name in selected_sheet_names:
        ensure_merge_output_not_cancelled()
        out_ws = None
        out_row = 1
        header_copied = False
        sheet_config = sheet_configs.get(target_sheet_name or '') if isinstance(sheet_configs, dict) else {}
        if not isinstance(sheet_config, dict):
            sheet_config = {}
        header_start_override = parse_merge_header_rows_override(sheet_config.get('header_start_row'))
        header_end_override = parse_merge_header_rows_override(sheet_config.get('header_end_row') or sheet_config.get('header_rows'))
        sheet_sort_column_input = str(sheet_config.get('sort_column') or sort_column_input).strip()
        sheet_sort_descending = str(sheet_config.get('sort_order') or ('desc' if sort_descending else 'asc')).lower() == 'desc'
        sheet_sort_requested = bool(sheet_sort_column_input)
        sheet_rows_for_sort = []
        for file_info in files:
            ensure_merge_output_not_cancelled()
            wb = None
            wb_values = None
            try:
                update_merge_job(
                    job_id,
                    stage='正在处理合并数据',
                    current_sheet=target_sheet_name or '第一个 Sheet',
                    current_file=file_info['filename'],
                    processed=processed_work,
                    total=total_work,
                    file_processed=file_processed_work,
                    file_total=file_total_work,
                    percent=round((processed_work / total_work) * 100)
                )
                wb, repaired_styles = load_workbook_with_style_fallback(file_info['path'], data_only=False)
                wb_values, repaired_value_styles = load_workbook_with_style_fallback(file_info['path'], data_only=True)
                style_warning = '文件样式表不兼容，已临时去除样式后合并。' if (repaired_styles or repaired_value_styles) else ''
                copy_source_styles = not (repaired_styles or repaired_value_styles)
                ws = get_merge_sheet(wb, target_sheet_name)
                ws_values = get_merge_sheet(wb_values, target_sheet_name)
                if ws is None or ws_values is None:
                    skipped_files.append({
                        'filename': file_info['filename'],
                        'sheet_name': target_sheet_name or '第一个 Sheet',
                        'reason': f"找不到 Sheet：{target_sheet_name}"
                    })
                    processed_work += 1
                    file_processed_work += 1
                    update_merge_job(
                        job_id,
                        stage='跳过缺少 Sheet 的文件',
                        current_sheet=target_sheet_name or '第一个 Sheet',
                        current_file=file_info['filename'],
                        processed=processed_work,
                        total=total_work,
                        file_processed=file_processed_work,
                        file_total=file_total_work,
                        percent=round((processed_work / total_work) * 100)
                    )
                    continue

                header_start_row, header_end_row = detect_merge_header_range(ws, ws_values)
                if header_start_override:
                    header_start_row = min(header_start_override, ws.max_row)
                if header_end_override:
                    header_end_row = min(header_end_override, ws.max_row)
                if header_end_row < header_start_row:
                    header_end_row = header_start_row
                max_output_col = max(max_output_col, ws.max_column)
                if out_ws is None:
                    out_ws = create_unique_sheet(out_wb, ws.title or target_sheet_name or '合并结果')
                if not header_copied:
                    for col in range(1, ws.max_column + 1):
                        letter = get_column_letter(col)
                        if ws.column_dimensions[letter].width:
                            out_ws.column_dimensions[letter].width = ws.column_dimensions[letter].width
                    header_output_start_row = out_row
                    max_header_col = ws.max_column
                    header_end = min(header_end_row, ws.max_row)
                    
                    for src_row_idx, (src_row, value_row) in enumerate(zip(
                        ws.iter_rows(min_row=header_start_row, max_row=header_end, max_col=max_header_col, values_only=False),
                        ws_values.iter_rows(min_row=header_start_row, max_row=header_end, max_col=max_header_col, values_only=False)
                    ), header_start_row):
                        copy_row_dimensions(ws, out_ws, src_row_idx, out_row)
                        for col_idx in range(max_header_col):
                            copy_cell_to_output(
                                src_row[col_idx],
                                value_row[col_idx],
                                out_ws.cell(out_row, col_idx + 1),
                                preserve_formulas,
                                0,
                                False,
                                copy_source_styles
                            )
                        out_row += 1
                    copy_header_merged_cells(ws, out_ws, header_start_row, header_end, header_output_start_row)
                    
                    for row in range(header_output_start_row, out_row):
                        for col in range(1, max_header_col + 1):
                            cell = out_ws.cell(row=row, column=col)
                            try:
                                if cell.alignment:
                                    cell.alignment = copy.copy(cell.alignment)
                                    cell.alignment.wrap_text = True
                                else:
                                    cell.alignment = MERGE_FALLBACK_ALIGNMENT_WRAP
                            except (IndexError, TypeError, ValueError, AttributeError):
                                cell.alignment = MERGE_FALLBACK_ALIGNMENT_WRAP
                    
                    header_copied = True

                sort_column_index = None
                if sheet_sort_requested:
                    sort_column_index = resolve_merge_sort_column(sheet_sort_column_input, ws, ws_values, header_start_row, header_end_row)
                    if not sort_column_index:
                        raise ValueError(f'Sheet「{ws.title}」排序依据未找到：{sheet_sort_column_input}。请重新选择该 Sheet 表头里的排序列。')
                start_row = min(header_end_row, ws.max_row) + 1
                copied_rows = 0
                max_col = ws.max_column
                
                if sheet_sort_requested:
                    for src_row_idx, (src_row, value_row) in enumerate(zip(
                        ws.iter_rows(min_row=start_row, max_row=ws.max_row, max_col=max_col, values_only=False),
                        ws_values.iter_rows(min_row=start_row, max_row=ws.max_row, max_col=max_col, values_only=False)
                    ), start_row):
                        value_list = [cell.value for cell in value_row]
                        if all(is_empty_value(value) for value in value_list):
                            continue
                        
                        sort_val = None
                        if sort_column_index and sort_column_index <= max_col:
                            sort_val = value_row[sort_column_index - 1].value if sort_column_index - 1 < len(value_row) else None
                        
                        sheet_rows_for_sort.append({
                            'sort_value': sort_val,
                            'sequence': len(sheet_rows_for_sort),
                            'row_height': ws.row_dimensions[src_row_idx].height,
                            'cells': [
                                build_merge_cell_snapshot(
                                    src_row[col_idx],
                                    value_row[col_idx],
                                    preserve_formulas,
                                    copy_source_styles
                                )
                                for col_idx in range(max_col)
                            ]
                        })
                        copied_rows += 1
                else:
                    for src_row_idx, (src_row, value_row) in enumerate(zip(
                        ws.iter_rows(min_row=start_row, max_row=ws.max_row, max_col=max_col, values_only=False),
                        ws_values.iter_rows(min_row=start_row, max_row=ws.max_row, max_col=max_col, values_only=False)
                    ), start_row):
                        value_list = [cell.value for cell in value_row]
                        if all(is_empty_value(value) for value in value_list):
                            continue
                        
                        copy_row_dimensions(ws, out_ws, src_row_idx, out_row)
                        for col_idx in range(max_col):
                            copy_cell_to_output(
                                src_row[col_idx],
                                value_row[col_idx],
                                out_ws.cell(out_row, col_idx + 1),
                                preserve_formulas,
                                out_row - src_row_idx,
                                False,
                                copy_source_styles
                            )
                        out_row += 1
                        copied_rows += 1

                merged_files.append({
                    'filename': file_info['filename'],
                    'sheet_name': ws.title,
                    'rows': copied_rows,
                    'header_start_row': header_start_row,
                    'header_end_row': header_end_row,
                    'header_rows': header_end_row,
                    'style_warning': style_warning
                })
                total_data_rows += copied_rows
                processed_work += 1
                file_processed_work += 1
                update_merge_job(
                    job_id,
                    stage='已处理一项',
                    current_sheet=target_sheet_name or '第一个 Sheet',
                    current_file=file_info['filename'],
                    current_rows=copied_rows,
                    processed=processed_work,
                    total=total_work,
                    file_processed=file_processed_work,
                    file_total=file_total_work,
                    percent=round((processed_work / total_work) * 100)
                )
            except Exception as exc:
                skipped_files.append({
                    'filename': file_info['filename'],
                    'sheet_name': target_sheet_name or '第一个 Sheet',
                    'reason': str(exc)
                })
                processed_work += 1
                file_processed_work += 1
                update_merge_job(
                    job_id,
                    stage='跳过异常文件，继续处理',
                    current_sheet=target_sheet_name or '第一个 Sheet',
                    current_file=file_info['filename'],
                    processed=processed_work,
                    total=total_work,
                    file_processed=file_processed_work,
                    file_total=file_total_work,
                    percent=round((processed_work / total_work) * 100)
                )
            finally:
                close_workbook_safely(wb)
                close_workbook_safely(wb_values)

        if sheet_sort_requested:
            ensure_merge_output_not_cancelled()
            if out_ws is None:
                processed_work += 1
                update_merge_job(
                    job_id,
                    stage='跳过排序：该 Sheet 没有成功合并的数据',
                    current_sheet=target_sheet_name or '第一个 Sheet',
                    current_file='',
                    processed=processed_work,
                    total=total_work,
                    file_processed=file_processed_work,
                    file_total=file_total_work,
                    percent=round((processed_work / total_work) * 100)
                )
                continue
            update_merge_job(
                job_id,
                stage='正在排序最终结果',
                current_sheet=target_sheet_name or '第一个 Sheet',
                current_file='',
                processed=processed_work,
                total=total_work,
                file_processed=file_processed_work,
                file_total=file_total_work,
                percent=round((processed_work / total_work) * 100)
            )
            try:
                for row_data in sorted_merge_rows(sheet_rows_for_sort, sheet_sort_descending):
                    if row_data['row_height']:
                        out_ws.row_dimensions[out_row].height = row_data['row_height']
                    for col, snapshot in enumerate(row_data['cells'], 1):
                        write_merge_cell_snapshot(snapshot, out_ws.cell(out_row, col), out_row)
                    out_row += 1
            except Exception:
                close_out_workbook()
                raise
            sorted_sheet_names.add(target_sheet_name or '第一个 Sheet')
            processed_work += 1
            update_merge_job(
                job_id,
                stage='已完成最终结果排序',
                current_sheet=target_sheet_name or '第一个 Sheet',
                current_file='',
                processed=processed_work,
                total=total_work,
                file_processed=file_processed_work,
                file_total=file_total_work,
                percent=round((processed_work / total_work) * 100)
            )

    if not merged_files:
        reason_text = '；'.join(f"{item['filename']} / {item.get('sheet_name', '')}：{item['reason']}" for item in skipped_files[:3])
        detail = f"。跳过原因：{reason_text}" if reason_text else ''
        close_out_workbook()
        cleanup_merge_source(temp_source)
        raise ValueError(f'没有文件被成功合并，请检查 Sheet 名和表头范围{detail}')

    ensure_merge_output_not_cancelled()
    update_merge_job(
        job_id,
        stage=f'正在保存合并结果：{output_filename}',
        current_sheet='',
        current_file='',
        processed=processed_work,
        total=total_work,
        file_processed=file_processed_work,
        file_total=file_total_work,
        percent=round((processed_work / total_work) * 100)
    )
    if default_ws in out_wb.worksheets and len(out_wb.worksheets) > 1:
        out_wb.remove(default_ws)
    try:
        mark_workbook_for_formula_recalculation(out_wb)
        out_wb.save(output_filepath)
    finally:
        close_out_workbook()

    result = {
        'message': '合并完成',
        'filename': output_filename,
        'output_dir': output_dir,
        'output_path': output_filepath,
        'source_type': source_type,
        'source_name': source_name,
        'file_count': len(set(item['filename'] for item in merged_files)),
        'sheet_count': len(set(item['sheet_name'] for item in merged_files)),
        'total_rows': total_data_rows,
        'max_column': max_output_col,
        'sort_column': sort_column_input,
        'sort_order': 'desc' if sort_descending else 'asc',
        'sorted_sheet_count': len(sorted_sheet_names),
        'sorted_sheet_names': sorted(sorted_sheet_names),
        'merged_files': merged_files,
        'skipped_files': skipped_files,
        'advanced_features': advanced_feature_labels,
        'license_status': license_status
    }
    cleanup_merge_source(temp_source)
    return result


def run_merge_job(job_id, data):
    try:
        log_event('开始执行多表合并任务', job_id=job_id, folder_path=data.get('folder_path'), file_count=len(data.get('filenames') or []))
        result = build_merge_folder_result(data, job_id)
        update_merge_job(
            job_id,
            status='done',
            stage='合并完成',
            processed=result.get('file_count', 0),
            total=result.get('file_count', 0),
            percent=100,
            result=result
        )
        log_event('多表合并任务完成', job_id=job_id, filename=result.get('filename'), file_count=result.get('file_count'), total_rows=result.get('total_rows'), output_dir=result.get('output_dir'))
    except MergeCancelled as exc:
        update_merge_job(job_id, status='cancelled', stage='已停止合并，可以调整配置后重新开始。', error=str(exc), percent=100)
        log_event('多表合并任务已取消', level='warning', job_id=job_id, reason=str(exc))
    except Exception as exc:
        log_exception('多表合并任务异常', job_id=job_id, error=str(exc))
        update_merge_job(job_id, status='error', stage='合并失败', error=str(exc), percent=100)
