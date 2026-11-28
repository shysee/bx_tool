# -*- coding: utf-8 -*-
"""
EPLAN PDF 转 Excel 转换工具
PyInstaller 打包构建脚本（由 打包为EXE.bat 调用，避免 cmd.exe 编码导致中文路径截断）
"""

import os
import sys
import subprocess


def main():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    os.chdir(base_dir)

    spec_file = os.path.join(base_dir, "EPLAN PDF 转 Excel.spec")
    dist_dir = os.path.join(base_dir, "转换工具")
    work_dir = os.path.join(base_dir, "build_gui")
    exe_path = os.path.join(dist_dir, "EPLAN PDF 转 Excel.exe")

    print("=" * 64)
    print("  正在打包 [EPLAN PDF 转 Excel 转换工具]...")
    print(f"  Python 解释器: {sys.executable}")
    print(f"  工作目录:      {base_dir}")
    print("=" * 64)

    if not os.path.isfile(spec_file):
        print(f"\n[错误] 未找到打包配置文件: {spec_file}")
        sys.exit(1)

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "EPLAN PDF 转 Excel.spec",
        "--distpath",
        "转换工具",
        "--workpath",
        "build_gui",
        "-y",
    ]

    result = subprocess.run(cmd)

    if result.returncode == 0 and os.path.isfile(exe_path):
        size_mb = os.path.getsize(exe_path) / (1024 * 1024)
        print("\n" + "=" * 64)
        print("  打包成功！")
        print(f"  可执行文件路径: {exe_path}")
        print(f"  文件大小:       {size_mb:.2f} MB")
        print("=" * 64)
        sys.exit(0)
    else:
        print("\n" + "=" * 64)
        print(f"  [错误] 打包失败（返回码: {result.returncode}），请检查上方日志输出。")
        print("=" * 64)
        sys.exit(result.returncode or 1)


if __name__ == "__main__":
    main()
