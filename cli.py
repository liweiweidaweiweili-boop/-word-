"""命令行接口。"""

import argparse
import sys
import os
from pathlib import Path

from .config import GeneratorConfig
from .generator import ContractGenerator


def _get_exe_dir():
    """获取 exe/脚本所在目录，处理 PyInstaller 打包的情况。"""
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent


def main():
    parser = argparse.ArgumentParser(
        description="批量生成合同：从 Excel 读取数据填充 Word 模板",
    )
    parser.add_argument("-c", "--config", default=None,
                        help="配置文件路径 (YAML)")
    parser.add_argument("-t", "--template", default=None,
                        help="Word 模板路径 (覆盖配置文件)")
    parser.add_argument("-d", "--data", default=None,
                        help="Excel 数据源路径 (覆盖配置文件)")
    parser.add_argument("-o", "--output", default=None,
                        help="输出目录 (覆盖配置文件)")
    parser.add_argument("-s", "--sheet", default=None,
                        help="Excel 工作表名称")
    parser.add_argument("--image-mode", default=None,
                        choices=["path", "embedded", "auto"],
                        help="图片模式: path=文件路径, embedded=嵌入图片, auto=自动")
    parser.add_argument("--image-base-dir", default=None,
                        help="图片路径模式下的基础目录")
    parser.add_argument("--output-naming", default=None,
                        help="输出文件命名模板，如 '{供应商名称}_{合同编号}'")
    parser.add_argument("--strict", action="store_true",
                        help="严格模式：数据中存在模板不包含的占位符时报错")
    parser.add_argument("--dry-run", action="store_true",
                        help="预演模式：只检查不生成文件")

    args = parser.parse_args()

    # 加载配置：优先 -c 参数，其次 exe 同目录下的 config.yaml
    if args.config:
        config = GeneratorConfig.from_yaml(args.config)
    else:
        default_config = _get_exe_dir() / "config.yaml"
        if default_config.exists():
            config = GeneratorConfig.from_yaml(str(default_config))
        else:
            config = GeneratorConfig()

    # 命令行覆盖
    config = config.merge_from_args(args)

    # 校验必要参数
    if not config.template_path:
        print("错误: 请指定 Word 模板路径 (-t 或在配置文件中设置)")
        sys.exit(1)
    if not config.data_path:
        print("错误: 请指定 Excel 数据源路径 (-d 或在配置文件中设置)")
        sys.exit(1)

    generator = ContractGenerator(config)

    if args.dry_run:
        print("=== 预演模式：只检查不生成文件 ===\n")
        results = generator.dry_run()
        ok_count = 0
        warn_count = 0
        for r in results:
            status_icon = "OK" if r["status"] == "ok" else "WARN"
            print(f"  [{status_icon}] 第{r['row']}行 → {r['file']}")
            for issue in r.get("issues", []):
                print(f"         {issue}")
            if r["status"] == "ok":
                ok_count += 1
            else:
                warn_count += 1
        print(f"\n共 {len(results)} 行数据: {ok_count} 正常, {warn_count} 有警告")
        return

    print(f"模板: {config.template_path}")
    print(f"数据: {config.data_path}")
    print(f"输出: {config.output_dir}")
    print(f"图片模式: {config.image_mode}")
    print()

    results = generator.run()

    ok_list = [r for r in results if r["status"] == "ok"]
    err_list = [r for r in results if r["status"] == "error"]

    for r in ok_list:
        print(f"  [OK] 第{r['row']}行 → {r['path']}")

    for r in err_list:
        print(f"  [FAIL] 第{r['row']}行: {r['error']}")

    print(f"\n完成: 生成 {len(ok_list)} 个, 失败 {len(err_list)} 个")

    if err_list:
        sys.exit(1)


if __name__ == "__main__":
    main()
