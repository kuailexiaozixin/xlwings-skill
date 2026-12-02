#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
门禁 K：配置表重复键扫描（P0 防护，从源头阻止 VBA 457 报错）
- xlwings 引擎在 RunPython 时按 PROJECT_NAME.conf 读取配置表，遇到重复键会抛 VBA 457。
- 本门禁在交付前静态扫描配置表 A 列，发现重复键即阻断，早于用户打开 Excel。

用法:
    python gate_k_config_duplicate.py --xlam-path path/to/your.xlam [--project-name xlwings]

说明（2026-12-01 修复 P1-5）：
    - 配置表按 PROJECT_NAME.conf 查找（默认 xlwings，对齐 SKILL.md 6.5.10 铁律 3）；
      找不到 {name}.conf/_{name}.conf 时回退到工作簿内任意 *.conf 表，避免白标项目
      （PROJECT_NAME≠myaddin）被旧版硬编码 myaddin.conf 误判。
    - 键存在性按模式判定：code-embed（RELEASE_EMBED_CODE=True）要求 Interpreter_Win，
      不要求 PYTHONPATH；PYTHONPATH 模式要求 PYTHONPATH。
"""
import argparse
import sys
import time


def find_config_sheet(wb, project_name):
    """按 PROJECT_NAME.conf 优先，回退任意 *.conf；返回 sheet 或 None。"""
    confs = []
    for s in wb.sheets:
        if s.name.endswith('.conf') or s.name.endswith('.Conf'):
            confs.append(s)
    for pref in ('%s.conf' % project_name, '_%s.conf' % project_name):
        for s in confs:
            if s.name == pref:
                return s
    # 回退：唯一 .conf 表
    if len(confs) == 1:
        return confs[0]
    if confs:
        # 多张 .conf：优先名字含 project_name，否则第一张
        for s in confs:
            if project_name.lower() in s.name.lower():
                return s
        return confs[0]
    return None

def _truthy(v):
    return str(v).strip().lower() in ('1', 'true', 'yes', 'on')

def scan_config_sheet(xlam_path, project_name='xlwings'):
    import xlwings as xw

    app = None
    try:
        app = xw.App(visible=False)
        time.sleep(2)
        wb = app.books.open(xlam_path)
        wb.api.IsAddin = False
        time.sleep(0.5)

        target = find_config_sheet(wb, project_name)
        if target is None:
            raise AssertionError(
                '配置表未找到（应为 %s.conf/_%s.conf，或工作簿内任意 *.conf）'
                % (project_name, project_name))

        # 读 A/B 列前 50 行
        keys_raw = target.range('A1:A50').value
        vals_raw = target.range('B1:B50').value
        conf = {}
        for i, k in enumerate(keys_raw):
            kk = str(k or '').strip()   # 空单元格 None → ''，避免误生成 'None' 键（对齐 gate_b）
            if kk:
                conf[kk] = str((vals_raw[i] if i < len(vals_raw) else None) or '').strip()
        keys = list(conf.keys())

        print(f'  配置表: {target.name}')
        print(f'  非空键: {keys}')

        # 1. 重复键检测（直接触发 457 的根因）
        seen = set()
        dups = []
        for k in keys:
            if k in seen:
                dups.append(k)
            else:
                seen.add(k)
        if dups:
            raise AssertionError(f'配置表存在重复键（将触发 VBA 457）：{sorted(set(dups))}')

        # 2. 关键键存在性（按模式判定）
        code_embed = _truthy(conf.get('RELEASE_EMBED_CODE', ''))
        if code_embed:
            if 'Interpreter_Win' not in conf:
                raise AssertionError('code-embed 模式配置表缺少 Interpreter_Win 键')
            print('  模式: code-embed（RELEASE_EMBED_CODE=True，免 PYTHONPATH）')
        else:
            if 'PYTHONPATH' not in conf:
                raise AssertionError('PYTHONPATH 模式配置表缺少 PYTHONPATH 键')
            print('  模式: PYTHONPATH 外部源码（要求 PYTHONPATH）')

        wb.api.IsAddin = True
        wb.close()
        return 'code-embed' if code_embed else 'PYTHONPATH'
    finally:
        if app is not None:
            try:
                app.quit()
            except Exception:
                pass
            time.sleep(1)


def main():
    parser = argparse.ArgumentParser(description='门禁 K：配置表重复键扫描')
    parser.add_argument('--xlam-path', required=True, help='产物 .xlam 绝对路径')
    parser.add_argument('--project-name', default='xlwings',
                        help='PROJECT_NAME，配置表查 %s.conf（默认 xlwings，对齐 SKILL 6.5.10 铁律 3）')
    args = parser.parse_args()

    try:
        mode = scan_config_sheet(args.xlam_path, project_name=args.project_name)
    except Exception as exc:  # noqa: BLE001
        print(f'门禁 K 失败: {exc}')
        sys.exit(1)

    if mode == 'code-embed':
        print('门禁 K 通过：配置表无重复键、Interpreter_Win 存在（code-embed，免 PYTHONPATH）')
    else:
        print('门禁 K 通过：配置表无重复键、PYTHONPATH 存在')


if __name__ == '__main__':
    main()
