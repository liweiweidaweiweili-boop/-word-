"""合同批量生成器 — 桌面启动器。

用法:
    python run_gui.py

PyInstaller 打包:
    pyinstaller --onefile --windowed --name "合同批量生成器" run_gui.py
"""

import sys
import os

if not getattr(sys, 'frozen', False):
    # 普通 Python 脚本环境：将父目录加入搜索路径，使 contract_generator 包可被导入
    _here = os.path.dirname(os.path.abspath(__file__))
    _parent = os.path.dirname(_here)
    if _parent not in sys.path:
        sys.path.insert(0, _parent)

from contract_generator.gui_app import main

if __name__ == "__main__":
    main()
