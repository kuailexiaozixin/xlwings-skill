"""
xlwings release 安装后冒烟测试（场景 C · code-embed 自包含版）

针对“便携运行时 + code-embed（代码嵌入 xlam 隐藏 sheet）”交付的安装目录做自检，
目标机无需安装 Python，全部子检查都由交付包内的 runtime/python.exe 执行。

验证 5 项不变量：
  [1/5] 安装目录结构：announcement_downloader.xlam + runtime/python.exe 齐备
  [2/5] 配置表：Interpreter_Win 指向 runtime；RELEASE_EMBED_CODE=True；嵌入映射非空
  [3/5] 嵌入代码完整性：从 xlam 隐藏 .py sheet 提取到临时目录，用捆绑运行时
        import announcement_downloader + src.* 全部成功
  [4/5] 触发路径（自包含后端）：用捆绑运行时拉起面板后端 src/server.py
  [5/5] 面板 API：探测该后端端口，GET / 返回 200

实现要点：
  · 子检查通过环境变量传路径（SMOKE_XLAM / SMOKE_INTERP / SMOKE_EXTRACT_DIR），
    避免把含反斜杠的 Windows 路径写进生成脚本的字符串字面量（会被转义吃掉）。
  · 本测试验证“自包含后端”：捆绑运行时能独立运行面板代码、HTTP 就绪。
  · 完整“点击按钮→弹出窗口”一层依赖 Excel 引擎 RunPython（官方）或
    WshShell.Run→runtime/python.exe（已实机验证的降级），需交互式桌面与 Excel；
    该交互层不在此冒烟范围内（见 references/10 的 WshShell 降级路径章节）。

用法：
  runtime\\python.exe smoke_test.py --install-dir <安装目录>
"""

import argparse
import os
import socket
import subprocess
import sys
import tempfile
import time

# 嵌入代码提取逻辑（在捆绑运行时内以 -c 执行；用 win32com 读 xlam 的 .py 隐藏 sheet）
_EXTRACT_SNIPPET = r'''
import sys, os, json
import win32com.client
def _cell(row):
    # 单列范围 .Value 在 n>1 时返回「每行一个 1 元素元组/列表」、n==1 时为标量；
    # 归一为标量再取文本，否则 str(r) 会把每行包成 ('text',) 元组字面量、破坏 .py 源码。
    cell = row[0] if isinstance(row, (tuple, list)) else row
    return "" if cell is None else str(cell)
xlam_path = os.environ["SMOKE_XLAM"]
out = os.environ["SMOKE_EXTRACT_DIR"]
excel = win32com.client.Dispatch("Excel.Application")
# 防御性：Dispatch 可能复用到一个半退出/异常的 Excel 实例，late-bound
# DynamicDispatch 上设属性会报 "can not be set"；失败不致命（仅影响是否隐藏窗口）。
try:
    excel.Visible = False
except Exception:
    pass
try:
    excel.DisplayAlerts = False
except Exception:
    pass
try:
    wb = excel.Workbooks.Open(xlam_path, UpdateLinks=0)
    cmap = {}
    for sheet in wb.Sheets:
        n = sheet.Name
        if "xlwings" in n.lower() and "conf" in n.lower():
            used = sheet.UsedRange
            for i in range(1, used.Rows.Count + 1):
                key = sheet.Cells(i, 1).Value
                if key is not None and str(key).strip() == "RELEASE_EMBED_CODE_MAP":
                    cmap = json.loads(sheet.Cells(i, 2).Value or "{}")
    for sheet in wb.Sheets:
        if sheet.Name.endswith(".py"):
            target = cmap.get(sheet.Name, sheet.Name)
            full = os.path.join(out, target)
            os.makedirs(os.path.dirname(full), exist_ok=True)
            used = sheet.UsedRange
            col_a = sheet.Range(sheet.Cells(1, 1),
                                sheet.Cells(used.Rows.Count, 1))
            vals = col_a.Value
            if used.Rows.Count == 1:
                vals = [vals]
            with open(full, "w", encoding="utf-8", newline="\n") as f:
                f.write("\n".join(_cell(row) for row in vals) + "\n")
    wb.Close(SaveChanges=False)
finally:
    excel.Quit()
print(out)
'''


def _python(install_dir):
    return os.path.join(install_dir, "runtime", "python.exe")


def _free_port():
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    s.bind(("127.0.0.1", 0))
    port = s.getsockname()[1]
    s.close()
    return port


def _run_subcheck(install_dir, code, name, env_extra, timeout=90):
    script_path = os.path.join(tempfile.gettempdir(), name)
    with open(script_path, "w", encoding="utf-8", newline="\n") as f:
        f.write(code)
    python_exe = _python(install_dir)
    env = os.environ.copy()
    env.update(env_extra)
    try:
        result = subprocess.run([python_exe, script_path], capture_output=True,
                                text=True, encoding="utf-8", errors="replace",
                                timeout=timeout, env=env)
        if result.stdout.strip():
            print(result.stdout.rstrip())
        if result.returncode != 0 and result.stderr:
            print("  STDERR: " + result.stderr.strip()[-400:])
        return result.returncode == 0
    finally:
        if os.path.exists(script_path):
            os.remove(script_path)


def check_install_dir(install_dir):
    print("\n[1/5] 检查安装目录结构（code-embed 自包含）")
    all_ok = True
    for item in ["announcement_downloader.xlam", "runtime"]:
        exists = os.path.exists(os.path.join(install_dir, item))
        print("  [%s] %s" % ("OK" if exists else "FAIL", item))
        all_ok = all_ok and exists
    exists = os.path.exists(_python(install_dir))
    print("  [%s] runtime/python.exe" % ("OK" if exists else "FAIL"))
    return all_ok and exists


def check_config(install_dir):
    print("\n[2/5] 检查配置表（Interpreter_Win / RELEASE_EMBED_CODE / 嵌入映射）")
    xlam_path = os.path.join(install_dir, "announcement_downloader.xlam")
    interp = _python(install_dir)
    code = r'''
import sys, os
import win32com.client
xlam_path = os.environ["SMOKE_XLAM"]
expected_interpreter = os.environ["SMOKE_INTERP"]
excel = win32com.client.Dispatch("Excel.Application")
# 防御性：Dispatch 可能复用到一个半退出/异常的 Excel 实例，late-bound
# DynamicDispatch 上设属性会报 "can not be set"；失败不致命（仅影响是否隐藏窗口）。
try:
    excel.Visible = False
except Exception:
    pass
try:
    excel.DisplayAlerts = False
except Exception:
    pass
try:
    wb = excel.Workbooks.Open(xlam_path, UpdateLinks=0)
    config = {}
    for sheet in wb.Sheets:
        if "xlwings" in sheet.Name.lower() and "conf" in sheet.Name.lower():
            used = sheet.UsedRange
            for i in range(1, used.Rows.Count + 1):
                key = sheet.Cells(i, 1).Value
                val = sheet.Cells(i, 2).Value
                if key is not None:
                    if val is None:
                        config[str(key).strip()] = ""
                    elif isinstance(val, bool):
                        config[str(key).strip()] = str(val)
                    else:
                        config[str(key).strip()] = str(val).strip()
    wb.Close(SaveChanges=False)
finally:
    excel.Quit()
checks = [("Interpreter_Win", expected_interpreter), ("RELEASE_EMBED_CODE", "True")]
all_ok = True
for key, expected in checks:
    actual = config.get(key, "<absent>")
    ok = actual.replace("/", "\\").lower() == expected.replace("/", "\\").lower()
    status = "OK" if ok else "FAIL"
    if not ok:
        all_ok = False
    print("  [" + status + "] " + key + " = " + repr(actual) + " (期望: " + repr(expected) + ")")
emap = config.get("RELEASE_EMBED_CODE_MAP", "").strip()
ok = len(emap) > 0 and "{" in emap
status = "OK" if ok else "FAIL"
if not ok:
    all_ok = False
print("  [" + status + "] RELEASE_EMBED_CODE_MAP 非空 (len=" + str(len(emap)) + ")")
sys.exit(0 if all_ok else 1)
'''
    env_extra = {"SMOKE_XLAM": xlam_path, "SMOKE_INTERP": interp}
    return _run_subcheck(install_dir, code, "_smoke_config.py", env_extra)


def check_embedded_code(install_dir):
    print("\n[3/5] 检查嵌入代码完整性（从 xlam 提取 → 捆绑运行时 import）")
    xlam_path = os.path.join(install_dir, "announcement_downloader.xlam")
    extract_dir = tempfile.mkdtemp(prefix="xlwings_smoke_")
    code = (
        _EXTRACT_SNIPPET
        + "import sys\n"
        + "sys.path[0:0] = [out]\n"
        + "mods = ['announcement_downloader', 'src.app', 'src.main', 'src.cninfo_api', 'src.server']\n"
        + "all_ok = True\n"
        + "for m in mods:\n"
        + "    try:\n"
        + "        __import__(m)\n"
        + "        print('  [OK] import ' + m)\n"
        + "    except Exception as e:\n"
        + "        print('  [FAIL] import ' + m + ': ' + str(e))\n"
        + "        all_ok = False\n"
        + "import sys as _s\n_s.exit(0 if all_ok else 1)\n"
    )
    env_extra = {"SMOKE_XLAM": xlam_path, "SMOKE_EXTRACT_DIR": extract_dir}
    return _run_subcheck(install_dir, code, "_smoke_embed.py", env_extra)


def check_trigger_backend(install_dir, port):
    print("\n[4/5] 触发路径：捆绑运行时拉起面板后端（src/server.py, 自包含）")
    xlam_path = os.path.join(install_dir, "announcement_downloader.xlam")
    python_exe = _python(install_dir)
    extract_dir = tempfile.mkdtemp(prefix="xlwings_smoke_run_")
    env = os.environ.copy()
    env["SMOKE_XLAM"] = xlam_path
    env["SMOKE_EXTRACT_DIR"] = extract_dir
    r = subprocess.run([python_exe, "-c", _EXTRACT_SNIPPET],
                       capture_output=True, text=True, encoding="utf-8",
                       errors="replace", timeout=90, env=env)
    if r.returncode != 0:
        print("  [FAIL] 提取嵌入代码失败:\n" + r.stdout + r.stderr[-300:])
        return False
    server_py = os.path.join(extract_dir, "src", "server.py")
    if not os.path.exists(server_py):
        print("  [FAIL] 提取目录缺少 src/server.py: " + extract_dir)
        return False
    srv = subprocess.Popen(
        [python_exe, server_py, "--port", str(port), "--host", "127.0.0.1"],
        cwd=extract_dir,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        stdout=open(os.path.join(extract_dir, "_server.log"), "wb"),
        stderr=subprocess.STDOUT, env=env,
    )
    print("  [OK] 已用捆绑运行时启动后端 src/server.py (PID=%d, port=%d)" % (srv.pid, port))
    check_trigger_backend._server = srv
    check_trigger_backend._extract_dir = extract_dir
    return True


def check_api(port):
    print("\n[5/5] 面板 API：GET / 返回 200（探测后端端口）")
    import urllib.request
    try:
        resp = urllib.request.urlopen("http://127.0.0.1:%d/" % port, timeout=8)
        content = resp.read().decode("utf-8", errors="replace")
        ok = resp.status == 200
        print("  [%s] GET / : %s OK, 内容长度=%d" % ("OK" if ok else "FAIL", resp.status, len(content)))
        return ok
    except Exception as e:
        print("  [FAIL] GET / : %s" % e)
        return False


def main():
    ap = argparse.ArgumentParser(description="xlwings release 安装后冒烟测试（code-embed 自包含）")
    ap.add_argument("--install-dir", required=True, help="安装目录路径")
    args = ap.parse_args()
    install_dir = os.path.abspath(args.install_dir)

    print("=== xlwings release 冒烟测试（code-embed 自包含）===")
    print("install-dir:", install_dir)

    ok1 = check_install_dir(install_dir)
    ok2 = check_config(install_dir)
    ok3 = check_embedded_code(install_dir)

    port = _free_port()
    ok4 = check_trigger_backend(install_dir, port)
    ok5 = False
    if ok4:
        import urllib.request
        for _ in range(140):  # 冷启动（新提取目录无 __pycache__）首次 import 重依赖链较慢
            try:
                urllib.request.urlopen("http://127.0.0.1:%d/" % port, timeout=1)
                break
            except Exception:
                if not check_trigger_backend._server.poll() is None:
                    break  # 服务端进程已退出
                time.sleep(0.5)
        ok5 = check_api(port)
        if not ok5:
            logp = os.path.join(check_trigger_backend._extract_dir, "_server.log")
            if os.path.exists(logp):
                tail = open(logp, encoding="utf-8", errors="replace").read()[-400:]
                if tail.strip():
                    print("  [服务端日志尾部] " + tail)
        srv = getattr(check_trigger_backend, "_server", None)
        if srv is not None:
            try:
                srv.terminate()
                try:
                    srv.wait(timeout=5)
                except Exception:
                    srv.kill()
            except Exception:
                pass

    print("\n=== 结果 ===")
    summary = {
        "1 安装目录结构": ok1,
        "2 配置表": ok2,
        "3 嵌入代码完整": ok3,
        "4 自包含后端触发": ok4,
        "5 面板 API HTTP 200": ok5,
    }
    for k, v in summary.items():
        print("  [%s] %s" % ("PASS" if v else "FAIL", k))
    all_ok = all(summary.values())
    print("\n总体:", "PASS" if all_ok else "FAIL")
    sys.exit(0 if all_ok else 1)


if __name__ == "__main__":
    main()
