"""构建 EXE 可执行文件。

用法:
    python build_exe.py

生成的 EXE 位于 dist/ 目录下。
"""

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).parent
PARENT = ROOT.parent  # c:\Users\86187 — 使 contract_generator 包可见


def build():
    """使用 PyInstaller 打包为单个 EXE。"""

    entry = str(ROOT / "run_gui.py")

    # 关键：从父目录运行，这样 contract_generator 包可以被正确导入
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--onefile",
        "--windowed",
        "--name", "合同批量生成器",
        "--paths", str(PARENT),  # 让 PyInstaller 在此搜索包
        "--hidden-import", "contract_generator",
        "--hidden-import", "contract_generator.config",
        "--hidden-import", "contract_generator.generator",
        "--hidden-import", "contract_generator.template_engine",
        "--hidden-import", "contract_generator.data_reader",
        "--hidden-import", "contract_generator.image_handler",
        "--hidden-import", "contract_generator.utils",
        "--hidden-import", "contract_generator.gui_app",
        "--hidden-import", "PIL._tkinter_finder",
        "--clean",
        "--noconfirm",
        entry,
    ]

    print("→ 正在打包，请稍候...")
    print(f"→ 入口: {entry}")
    print(f"→ 搜索路径: {PARENT}\n")

    result = subprocess.run(cmd, cwd=str(ROOT))
    if result.returncode == 0:
        exe = ROOT / "dist" / "合同批量生成器.exe"
        if exe.exists():
            print(f"\n打包成功！")
            print(f"  EXE 位置: {exe}")
            print(f"  文件大小: {exe.stat().st_size / 1024 / 1024:.1f} MB")
        else:
            print(f"\nPyInstaller 完成，请在 dist/ 目录查看")
    else:
        print("\n打包失败，请检查上方错误信息")
        sys.exit(1)


if __name__ == "__main__":
    build()
