#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
门禁 E：交付前最终验证（交付前执行）
- E1. 文件存在性与大小
- E2. ZIP 分发文件（如果使用）与模块名一致性
- E3. Python 模块可导入验证
- E4. 可执行产物冒烟：调用模块内核心函数（可选）

支持两种分发模式（对齐 SKILL.md 6.5.10 release_tool 铁律 3 与 smoke_test.py 第 3 项）：
- PYTHONPATH 模式（默认）：--module 指定要导入的入口模块，--proj-dir 指向源码目录
- code-embed 模式（--code-embed）：业务代码内嵌 xlam 隐藏 .py sheet，无磁盘业务模块；
  此时 --proj-dir 指向 runtime/Lib/site-packages，E3 改为验证 embedded_code_extractor
  可导入并具备 VBA 契约符号（runpython_embedded_code / dump_embedded_code），E4 跳过。

用法:
    # PYTHONPATH 模式
    python gate_e_final_delivery.py --xlam-path path/to/your.xlam \
        --proj-dir path/to/python/code --module your_module [--func main]

    # code-embed 模式（--proj-dir 指向 runtime/Lib/site-packages）
    python gate_e_final_delivery.py --xlam-path path/to/your.xlam \
        --proj-dir path/to/runtime/Lib/site-packages --code-embed
"""
import argparse
import os
import sys
import zipfile

# VBA 端在 RunPython 时 import 并调用的契约符号（embedded_code_extractor.py 必须提供）
CONTRACT_SYMBOLS = ('runpython_embedded_code', 'dump_embedded_code')

def main():
    parser = argparse.ArgumentParser(description='门禁 E：交付前最终验证')
    parser.add_argument('--xlam-path', required=True, help='产物 .xlam/.xlsm 绝对路径')
    parser.add_argument('--proj-dir', required=True,
                        help='PYTHONPATH 模式：Python 代码目录；code-embed 模式：runtime/Lib/site-packages')
    parser.add_argument('--module', default='',
                        help='入口 Python 模块名（PYTHONPATH 模式 E3 导入用；code-embed 模式忽略）')
    parser.add_argument('--func', default='', help='模块内可调用函数名（可选，E4 冒烟用）')
    parser.add_argument('--code-embed', action='store_true',
                        help='code-embed 模式（RELEASE_EMBED_CODE=True）：业务代码内嵌 xlam 隐藏 sheet，'
                             '无磁盘业务模块；E3 验证 embedded_code_extractor 可导入，E4 跳过')
    args = parser.parse_args()

    errors = []

    # E1. 文件存在性与大小
    if not os.path.exists(args.xlam_path):
        errors.append(f'xlam 不存在: {args.xlam_path}')
    else:
        size = os.path.getsize(args.xlam_path)
        if size < 10000:
            errors.append(f'xlam 文件过小: {size} 字节')
        else:
            print(f'  E1 文件大小: {size} 字节 ✅')

    # E2. ZIP 分发文件（如果使用）
    dist_dir = os.path.dirname(args.xlam_path)
    zip_path = os.path.join(dist_dir, os.path.splitext(os.path.basename(args.xlam_path))[0] + '.zip')
    if os.path.exists(zip_path):
        with zipfile.ZipFile(zip_path, 'r') as z:
            py_files = [n for n in z.namelist() if n.endswith('.py')]
            if not py_files:
                errors.append('E2 ZIP 中缺少 Python 文件')
            if args.code_embed:
                print(f'  E2 ZIP 存在（code-embed：模块在 xlam 内，ZIP 仅信息性）: {len(py_files)} 个 .py')
            elif not any(args.module in n for n in py_files):
                errors.append(f'E2 ZIP 中缺少模块 {args.module}')
            else:
                print(f'  E2 ZIP 含模块: {[n for n in py_files if args.module in n]} ✅')
    else:
        if args.code_embed:
            print('  E2 code-embed 模式：代码内嵌 xlam 隐藏 sheet，无 ZIP（依赖 runtime/embedded_code_extractor）')
        else:
            print('  E2 未使用 ZIP 分发（依赖 PYTHONPATH）')

    # E3. Python 模块可导入验证
    sys.path.insert(0, args.proj_dir)
    if os.path.exists(zip_path):
        sys.path.insert(0, zip_path)
    if args.code_embed:
        # code-embed：业务代码内嵌 xlam，按铁律 3 验证 runtime 侧 embedded_code_extractor 可导入
        # 并具备 VBA 端调用的契约符号（runpython_embedded_code / dump_embedded_code）
        try:
            extractor = __import__('embedded_code_extractor')
            missing = [s for s in CONTRACT_SYMBOLS if not hasattr(extractor, s)]
            if missing:
                errors.append(f'E3 embedded_code_extractor 缺少 VBA 契约符号: {missing}')
            else:
                print(f'  E3 embedded_code_extractor 可导入（含契约符号 {list(CONTRACT_SYMBOLS)}）✅')
        except ImportError as exc:
            errors.append(f'E3 code-embed 模式 embedded_code_extractor 导入失败: {exc}')
    else:
        if not args.module:
            errors.append('E3 PYTHONPATH 模式必须提供 --module（要导入的入口模块名）')
        else:
            try:
                mod = __import__(args.module)
                print(f'  E3 Python 模块导入: {args.module} ✅')
            except ImportError as exc:
                errors.append(f'E3 模块导入失败: {exc}')

    # E4. 核心函数冒烟（可选；code-embed 模式业务模块不在磁盘，跳过）
    if args.code_embed:
        print('  E4 code-embed 模式：业务模块内嵌 xlam，跳过磁盘函数冒烟（由 smoke_test/gate_j 在 runtime 上验证）')
    elif args.func and not errors:
        try:
            mod = sys.modules.get(args.module)
            if mod is not None and hasattr(mod, args.func):
                getattr(mod, args.func)
                print(f'  E4 函数 {args.func} 存在（未执行，避免副作用）✅')
        except Exception as exc:  # noqa: BLE001
            errors.append(f'E4 函数检查异常: {exc}')

    if errors:
        print(f'门禁 E 失败（{len(errors)} 项）:')
        for e in errors:
            print(f'  - {e}')
        sys.exit(1)

    print('✅ 门禁 E 通过，可以交付')

if __name__ == '__main__':
    main()
