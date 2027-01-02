# -*- coding: utf-8 -*-
"""ExcelKit 环境与授权自检（被体检脚本调用，也可直接 python _check_env.py 运行）"""
import os
import sys
import platform

BASE = os.path.dirname(os.path.abspath(__file__))
os.chdir(BASE)
if BASE not in sys.path:
    sys.path.insert(0, BASE)

# 防呆：体检工具必须和程序本体放在同一层
_missing = [n for n in ("core.py", "app.py") if not os.path.isfile(os.path.join(BASE, n))]
if _missing:
    print("")
    print("================================================================")
    print("  [放错位置了] 体检工具必须和程序放在同一个文件夹里")
    print("================================================================")
    print("")
    print("  当前目录: %s" % BASE)
    print("  这个目录里找不到: %s" % "、".join(_missing))
    print("")
    print("  正确做法：")
    print("   1. 把发布包【整体解压】成一个文件夹（别在压缩包里直接双击）")
    print("   2. 进入解压出来的文件夹，双击里面的【体检工具_...】")
    print("   3. 那个文件夹里应该能看到 app.py、core.py、license 文件夹")
    print("")
    print("  如果你是把体检工具单独拷到了桌面或别的目录，请把它放回工具文件夹再运行。")
    print("")
    sys.exit(1)

print("---------- 1. 运行环境 ----------")
print("  系统        : %s %s (%s)" % (platform.system(), platform.release(), platform.machine()))
print("  Python 版本 : %d.%d.%d" % sys.version_info[:3])
print("  Python 路径 : %s" % sys.executable)
print("  程序目录    : %s" % BASE)

print("")
print("---------- 2. 依赖检查 ----------")
try:
    from importlib.metadata import version as _pkg_version, PackageNotFoundError
except Exception:  # pragma: no cover
    _pkg_version = None
    PackageNotFoundError = Exception


def _ver(dist_name):
    if _pkg_version is None:
        return ""
    try:
        return _pkg_version(dist_name)
    except Exception:
        return ""


missing = []
for name, imp in (("flask", "flask"), ("openpyxl", "openpyxl"),
                  ("cryptography", "cryptography"), ("flask_cors", "flask_cors")):
    try:
        __import__(imp)
        print("  [OK]   %-14s %s" % (name, _ver(name)))
    except Exception as exc:
        missing.append(name)
        print("  [缺失] %-14s -> %s" % (name, type(exc).__name__))
print("")
print("  依赖结论: %s" % ("全部就绪" if not missing else "缺少 " + "、".join(missing) + "（需联网安装）"))

print("")
print("---------- 3. 授权文件检查 ----------")
pub = os.path.join(BASE, "license", "public_key.pem")
lic = os.path.join(BASE, "license", "license.json")
qr = os.path.join(BASE, "static", "js", "qr-loader.js")
if os.path.isfile(pub):
    print("  [OK]   license/public_key.pem 存在（%d 字节）" % os.path.getsize(pub))
else:
    print("  [致命] license/public_key.pem 缺失 —— 会导致体验授权验签失败")
print("  [信息] license/license.json %s" % ("存在（已导入正式授权）" if os.path.isfile(lic) else "不存在（走默认体验授权）"))
print("  [信息] static/js/qr-loader.js %s" % ("存在" if os.path.isfile(qr) else "缺失（会导致二维码完整性校验失败）"))

print("")
print("---------- 4. 授权状态（核心）----------")
try:
    import core
    st = core.get_license_status()
    print("  机器码      : %s" % st.get("machine_code"))
    print("  套餐        : %s / %s" % (st.get("plan_code"), st.get("plan_name")))
    print("  每月上限    : %s" % st.get("monthly_limit"))
    print("  本月剩余    : %s" % st.get("monthly_remaining"))
    print("  授权有效    : %s" % st.get("valid"))
    print("  提示信息    : %s" % st.get("message"))
    print("  下次重置    : %s" % st.get("next_reset_at"))
    print("")
    if not st.get("valid"):
        print("  >> 结论: 授权无效，增强功能会被锁死")
    elif st.get("plan_code") == "trial":
        print("  >> 结论: 体验授权，正常可用（每台电脑每月 %s 次）" % st.get("monthly_limit"))
    else:
        print("  >> 结论: 正式授权生效")
except Exception as exc:
    import traceback
    print("  [异常] 读取授权状态失败: %s: %s" % (type(exc).__name__, exc))
    traceback.print_exc()

print("")
print("---------- 5. 端口占用 ----------")
port = os.environ.get("FLASK_PORT", "5001")
print("  目标端口: %s" % port)
if platform.system().lower() == "windows":
    os.system('netstat -ano | findstr ":%s " | findstr LISTENING' % port)
else:
    os.system('lsof -nP -iTCP:%s -sTCP:LISTEN 2>/dev/null || echo "  端口空闲"' % port)

print("")
print("---------- 6. 最近错误日志 ----------")
log_path = os.path.join(BASE, "logs", "app.log")
if os.path.isfile(log_path):
    import datetime as _dt
    cutoff = _dt.datetime.now() - _dt.timedelta(days=3)
    total = 0
    recent = []
    last_ts = None
    with open(log_path, "r", encoding="utf-8", errors="ignore") as fh:
        for line in fh:
            low = line.lower()
            if not ("error" in low or "异常" in line or "失败" in line or "traceback" in low):
                continue
            total += 1
            ts = None
            try:
                ts = _dt.datetime.strptime(line[:19], "%Y-%m-%d %H:%M:%S")
            except Exception:
                ts = None
            if ts is not None:
                last_ts = ts
            # 多行 traceback 的续行没有时间戳，跟随上一条日志的时间
            effective_ts = ts if ts is not None else last_ts
            if effective_ts is None or effective_ts >= cutoff:
                recent.append(line.rstrip())
    print("  日志文件: %s" % log_path)
    print("  历史错误行合计 %d 条，其中最近 3 天 %d 条" % (total, len(recent)))
    print("")
    for line in recent[-15:]:
        print("  " + line[:300])
    if not recent:
        print("  （最近 3 天无错误记录）")
    if total > len(recent):
        print("")
        print("  更早的 %d 条历史错误已省略（多为旧版本遗留，一般与当前问题无关）" % (total - len(recent)))
else:
    print("  logs/app.log 不存在（服务还没成功启动过，或工作目录不同）")

print("")
print("================================================================")
print("  体检结束。请把以上完整内容截图发给开发者。")
print("================================================================")
