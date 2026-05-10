"""配置管理：dataclass + YAML 加载 + 命令行参数合并。"""

from dataclasses import dataclass, field
from typing import Optional
from pathlib import Path

import yaml


@dataclass
class GeneratorConfig:
    template_path: str = ""
    data_path: str = ""
    sheet_name: Optional[str] = None
    header_row: int = 1
    data_start_row: int = 2
    placeholder_pattern: str = r"\{\{(.+?)\}\}"
    image_mode: str = "auto"          # "path" | "embedded" | "auto"
    image_base_dir: str = ""
    image_column_suffix: str = "_image"
    output_dir: str = "output/"
    output_naming: str = "{供应商名称}_{合同编号}"
    strict_placeholders: bool = False
    skip_invalid_rows: bool = True
    # 明细表配置
    detail_sheet: str = "供货清单"
    detail_match_column: str = "供应商名称"
    detail_marker: str = "明细行"

    @classmethod
    def from_yaml(cls, yaml_path: str) -> "GeneratorConfig":
        path = Path(yaml_path)
        if not path.exists():
            raise FileNotFoundError(f"配置文件不存在: {yaml_path}")

        config_dir = path.resolve().parent

        with open(path, "r", encoding="utf-8") as f:
            data = yaml.safe_load(f) or {}

        template = data.get("template", {})
        data_source = data.get("data_source", {})
        images = data.get("images", {})
        output = data.get("output", {})
        processing = data.get("processing", {})
        detail = data.get("detail", {})

        def _resolve(rel_path: str, base: Path) -> str:
            """将相对路径解析为绝对路径，绝对路径原样返回。"""
            if not rel_path:
                return rel_path
            p = Path(rel_path)
            if p.is_absolute():
                return rel_path
            return str(base / p)

        return cls(
            template_path=_resolve(template.get("path", ""), config_dir),
            data_path=_resolve(data_source.get("path", ""), config_dir),
            sheet_name=data_source.get("sheet_name"),
            header_row=data_source.get("header_row", 1),
            data_start_row=data_source.get("data_start_row", 2),
            placeholder_pattern=template.get("placeholder_pattern", r"\{\{(.+?)\}\}"),
            image_mode=images.get("mode", "auto"),
            image_base_dir=_resolve(images.get("base_dir", ""), config_dir),
            image_column_suffix=images.get("column_suffix", "_image"),
            output_dir=_resolve(output.get("dir", "output/"), config_dir),
            output_naming=output.get("naming", "{供应商名称}_{合同编号}"),
            strict_placeholders=processing.get("strict", False),
            skip_invalid_rows=processing.get("skip_invalid_rows", True),
            detail_sheet=detail.get("sheet", "供货清单"),
            detail_match_column=detail.get("match_column", "供应商名称"),
            detail_marker=detail.get("marker", "明细行"),
        )

    def merge_from_args(self, args: dict) -> "GeneratorConfig":
        """用命令行参数覆盖配置字段（非 None 值才覆盖）。"""
        arg_mapping = {
            "template": "template_path",
            "data": "data_path",
            "output": "output_dir",
            "sheet": "sheet_name",
            "image_mode": "image_mode",
            "image_base_dir": "image_base_dir",
            "output_naming": "output_naming",
        }
        for arg_name, field_name in arg_mapping.items():
            val = getattr(args, arg_name, None)
            if val is not None:
                setattr(self, field_name, val)

        if getattr(args, "strict", False):
            self.strict_placeholders = True

        return self
