"""主编排逻辑：连接模板引擎、数据读取和图片处理，逐行生成合同。"""

import traceback
from pathlib import Path
from typing import List, Dict

from .config import GeneratorConfig
from .template_engine import TemplateEngine
from .data_reader import DataReader
from .image_handler import ImageHandler
from .utils import number_to_rmb_upper


class ContractGenerator:
    """批量合同生成器。"""

    def __init__(self, config: GeneratorConfig):
        self.config = config

    def run(self) -> List[Dict]:
        """
        执行批量生成。

        返回: [{"row": i, "status": "ok"/"error", "path"/"error": str}, ...]
        """
        # 1. 加载模板，提取占位符列表
        engine = TemplateEngine(
            placeholder_pattern=self.config.placeholder_pattern,
            image_suffix=self.config.image_column_suffix,
        )
        engine.load(self.config.template_path)
        placeholders = engine.extract_placeholders()
        template_keys = set(placeholders.keys())

        # 2. 读取数据
        reader = DataReader(
            data_path=self.config.data_path,
            sheet_name=self.config.sheet_name,
            header_row=self.config.header_row,
            data_start_row=self.config.data_start_row,
        )
        rows = reader.read()
        if not rows:
            return [{"row": 0, "status": "error", "error": "Excel 中没有有效数据行"}]

        # 3. 校验
        if self.config.strict_placeholders:
            _, warnings = reader.read_with_validation(template_keys)
            for w in warnings:
                print(f"[警告] {w}")

        # 4. 预加载嵌入图片（如需要）
        data_dir = str(Path(self.config.data_path).parent)
        image_handler = ImageHandler(
            image_mode=self.config.image_mode,
            image_base_dir=self.config.image_base_dir,
            data_source_dir=data_dir,
        )
        if self.config.image_mode in ("embedded", "auto"):
            image_handler.preload_embedded_images(
                self.config.data_path, self.config.sheet_name
            )

        # 5. 确定哪些列是图片列
        if rows:
            text_keys = {k for k in rows[0].keys()
                         if not k.endswith(self.config.image_column_suffix)}
            image_keys = {k for k in rows[0].keys()
                          if k.endswith(self.config.image_column_suffix)}

        # 将模板文件读入内存，避免每行重复磁盘 IO
        with open(self.config.template_path, 'rb') as _f:
            _template_bytes = _f.read()

        # 6. 逐行生成
        results = []
        for i, row_data in enumerate(rows):
            try:
                eng = TemplateEngine(
                    placeholder_pattern=self.config.placeholder_pattern,
                    image_suffix=self.config.image_column_suffix,
                )
                eng.load(template_bytes=_template_bytes)

                # 文本替换 — 批量处理，只扫描文档一次
                batch = {}
                for key in text_keys:
                    if key in template_keys:
                        val = row_data.get(key)
                        if val is None:
                            val = ""
                        batch[key] = str(val)
                eng.replace_text_batch(batch)

                # 图片替换
                for key in image_keys:
                    if key in template_keys:
                        cell_val = row_data.get(key)
                        col_idx = list(row_data.keys()).index(key)
                        img_stream = image_handler.get_image(
                            cell_val, row=i + self.config.data_start_row, col=col_idx
                        )
                        if img_stream:
                            img_stream, w, h = ImageHandler.normalize_image(img_stream)
                            eng.replace_image(key, img_stream, width=w, height=h)
                        else:
                            # 无图片时清除占位符
                            eng.replace_text(key, "")

                # ── 明细表填充 ────────────────────────────
                total_amount = 0.0
                detail_data = reader.read_detail(
                    sheet_name=self.config.detail_sheet,
                    match_column=self.config.detail_match_column,
                    match_value=row_data.get(self.config.detail_match_column, ""),
                )

                if detail_data:
                    # 自动编号和计算金额
                    for idx, item in enumerate(detail_data, 1):
                        item["序号"] = str(idx)
                        # 如果 Excel 中金额列为空，自动计算 数量×单价
                        if "金额" in item and (item["金额"] is None or item["金额"] == ""):
                            qty = float(item.get("数量", 0) or 0)
                            price = float(item.get("单价", 0) or 0)
                            item["金额"] = f"{qty * price:.2f}"
                        if "金额" in item and item["金额"] is not None:
                            try:
                                total_amount += float(item["金额"])
                            except (ValueError, TypeError):
                                pass

                    eng.fill_table_rows(self.config.detail_marker, detail_data)

                # 总价替换
                eng.replace_text("总价小写", f"{total_amount:.2f}")
                eng.replace_text("总价大写", number_to_rmb_upper(total_amount))

                # 不含税金额计算（从 Excel 税率列读取）
                tax_raw = row_data.get("税率")
                if tax_raw is not None and tax_raw != "":
                    try:
                        tax_rate = self._parse_tax_rate(tax_raw)
                        tax_excluded = total_amount / (1 + tax_rate)
                        eng.replace_text("不含税金额", f"{tax_excluded:.2f}")
                        eng.replace_text("不含税金额大写", number_to_rmb_upper(tax_excluded))
                        eng.replace_text("税额", f"{total_amount - tax_excluded:.2f}")
                        eng.replace_text("税额大写", number_to_rmb_upper(total_amount - tax_excluded))
                    except (ValueError, TypeError, ZeroDivisionError):
                        pass

                # 生成文件名
                filename = self._make_filename(row_data, i)
                output_path = Path(self.config.output_dir) / filename
                output_path.parent.mkdir(parents=True, exist_ok=True)
                eng.save(str(output_path))

                results.append({"row": i + 1, "status": "ok", "path": str(output_path)})

            except Exception as e:
                if self.config.skip_invalid_rows:
                    tb = traceback.format_exc()
                    results.append({"row": i + 1, "status": "error", "error": f"{e}\n{tb}"})
                else:
                    raise

        return results

    def _make_filename(self, row_data: dict, row_index: int) -> str:
        """根据命名模板生成输出文件名。"""
        try:
            safe_data = {}
            for k, v in row_data.items():
                safe_val = str(v) if v is not None else ""
                # 移除文件名中不允许的字符
                safe_val = safe_val.replace('/', '_').replace('\\', '_').replace(':', '_')
                safe_data[k] = safe_val
            name = self.config.output_naming.format(**safe_data, row_index=row_index + 1)
        except (KeyError, ValueError):
            name = f"contract_{row_index + 1}"
        return f"{name}.docx"

    @staticmethod
    def _parse_tax_rate(raw) -> float:
        """解析税率值，支持多种格式。

        - "13%" 或 "13" 或 13 → 0.13（整数或带%视为百分比）
        - 0.13 或 "0.13" → 0.13（小数直接使用）
        """
        if isinstance(raw, str):
            raw = raw.strip().rstrip('%')
            raw = float(raw)
        raw = float(raw)
        if raw > 1:  # 百分比形式：13 → 0.13
            raw = raw / 100
        return raw

    def dry_run(self) -> List[Dict]:
        """预演模式：检查但不实际生成文件。"""
        reader = DataReader(
            data_path=self.config.data_path,
            sheet_name=self.config.sheet_name,
            header_row=self.config.header_row,
            data_start_row=self.config.data_start_row,
        )
        rows = reader.read()

        engine = TemplateEngine(
            placeholder_pattern=self.config.placeholder_pattern,
            image_suffix=self.config.image_column_suffix,
        )
        engine.load(self.config.template_path)
        placeholders = engine.extract_placeholders()
        template_keys = set(placeholders.keys())

        if not rows:
            return [{"row": 0, "status": "error", "error": "Excel 中没有有效数据行"}]

        results = []
        for i, row_data in enumerate(rows):
            filename = self._make_filename(row_data, i)
            issues = []

            for key in row_data:
                if key not in template_keys and self.config.strict_placeholders:
                    issues.append(f"列 '{key}' 在模板中无对应占位符")

            # 自动计算的占位符，不需要 Excel 中有对应列
            computed = {"总价小写", "总价大写", "不含税金额", "不含税金额大写", "税额", "税额大写"}
            for key in template_keys - computed:
                if key not in row_data and not key.startswith(self.config.detail_marker):
                    issues.append(f"占位符 '{key}' 在 Excel 中无对应列")

            results.append({
                "row": i + 1,
                "status": "warning" if issues else "ok",
                "file": filename,
                "issues": issues,
            })

        return results
