"""PyInstaller 打包入口 — 双击运行或命令行使用。"""
import sys
import os

if getattr(sys, 'frozen', False):
    # PyInstaller onefile 模式：exe 解压到临时目录运行，
    # 将工作目录切到 exe 所在目录，以便找到同目录下的 config.yaml 等文件。
    _base = os.path.dirname(sys.executable)
    os.chdir(_base)
else:
    # 普通 Python 脚本：将父目录加入 sys.path，确保 contract_generator 包可被导入，
    # 无论从哪个目录执行 python run.py 都能正常工作。
    _base = os.path.dirname(os.path.abspath(__file__))
    _parent = os.path.dirname(_base)
    if _parent not in sys.path:
        sys.path.insert(0, _parent)

from contract_generator.cli import main

if __name__ == "__main__":
    main()
