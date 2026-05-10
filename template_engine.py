"""模板引擎：Word 文档占位符查找与替换。

处理 Word 将 {{placeholder}} 拆分到多个 run 的经典问题：
全文拼接 → 正则匹配 → 反向映射到各 run 偏移位置。
"""

import re
import io
from dataclasses import dataclass, field
from typing import List, Dict, Optional, Tuple
from pathlib import Path

from docx import Document
from docx.shared import Inches
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn


@dataclass
class RunSegment:
    """占位符在单个 run 中的片段位置。"""
    run_index: int
    start_in_run: int
    end_in_run: int


@dataclass
class Placeholder:
    """文档中一个占位符的完整位置信息。"""
    key: str
    paragraph: Paragraph
    full_span_start: int
    full_span_end: int
    segments: List[RunSegment] = field(default_factory=list)
    is_image: bool = False


class TemplateEngine:
    """Word 模板引擎：查找占位符、替换文本、替换图片。"""

    def __init__(self, placeholder_pattern: str = r"\{\{(.+?)\}\}", image_suffix: str = "_image"):
        self.pattern = re.compile(placeholder_pattern)
        self.image_suffix = image_suffix
        self.doc: Optional[Document] = None

    def load(self, template_path: str = "", template_bytes: bytes = None):
        """加载 Word 模板文件。可传入路径或 bytes（从内存加载，避免重复磁盘 IO）。"""
        if template_bytes:
            self.doc = Document(io.BytesIO(template_bytes))
        else:
            path = Path(template_path)
            if not path.exists():
                raise FileNotFoundError(f"模板文件不存在: {template_path}")
            self.doc = Document(str(path))

    def extract_placeholders(self) -> Dict[str, List[Placeholder]]:
        """提取文档中所有占位符，返回 {key: [Placeholder, ...]}。"""
        if self.doc is None:
            raise RuntimeError("请先调用 load() 加载模板")

        result: Dict[str, List[Placeholder]] = {}
        for paragraph in self._iter_all_paragraphs():
            places = self._find_in_paragraph(paragraph)
            for p in places:
                result.setdefault(p.key, []).append(p)
        return result

    def replace_text(self, key: str, value: str):
        """将文档中所有 {{key}} 占位符替换为 value 文本。"""
        max_iter = 1000  # 安全上限
        for _ in range(max_iter):
            all_places = self.extract_placeholders()
            places = all_places.get(key, [])
            if not places:
                break
            self._replace_text_single(places[0], value)

    def replace_image(self, key: str, image_source, width: float = None, height: float = None):
        """在占位符位置插入图片。image_source 可以是文件路径或 BytesIO。"""
        max_iter = 1000  # 安全上限
        for _ in range(max_iter):
            all_places = self.extract_placeholders()
            places = all_places.get(key, [])
            if not places:
                break
            self._insert_image_at_placeholder(places[0], image_source, width, height)

    def replace_text_batch(self, replacements: dict):
        """批量替换多个占位符 — 只扫描文档一次，大幅提升性能。"""
        all_places = self.extract_placeholders()

        # 收集所有需要处理的占位符，计算其在文档中的全局位置用于右→左排序
        indexed_places = []
        for key, value in replacements.items():
            for place in all_places.get(key, []):
                indexed_places.append((place, str(value)))
        if not indexed_places:
            return

        # 构建段落序号映射
        para_index = {}
        for idx, para in enumerate(self._iter_all_paragraphs()):
            para_index[id(para)] = idx

        # 按 (段落序号, 段内绝对偏移) 降序排列 → 从右到左处理，避免索引失效
        indexed_places.sort(
            key=lambda pv: (para_index.get(id(pv[0].paragraph), 0), self._para_offset(pv[0])),
            reverse=True,
        )

        for place, value in indexed_places:
            self._replace_text_single(place, value)

    def _para_offset(self, place: Placeholder) -> int:
        """计算占位符在段落内的绝对起始字符偏移。"""
        if not place.segments:
            return 0
        seg = place.segments[0]
        total = 0
        for r in place.paragraph.runs[:seg.run_index]:
            total += len(r.text)
        return total + seg.start_in_run

    def fill_table_rows(self, marker_prefix: str, data: list):
        """在含 marker 占位符的表格中，按数据列表动态生成行。

        Word 模板中留一行含 {{marker_prefix_xxx}} 的模板行作为克隆源。
        每个 data 元素是一个 dict，key 为列后缀（如 "产品名称"），
        value 为填入的值。模板行在填充后被删除。

        Example:
            eng.fill_table_rows("明细行", [
                {"序号": "1", "产品名称": "胶水", "数量": "100", ...},
                {"序号": "2", "产品名称": "螺丝", "数量": "200", ...},
            ])
        """
        if self.doc is None:
            raise RuntimeError("请先调用 load() 加载模板")

        # 找到含 marker 占位符的表格和行
        target_table = None
        template_row_idx = None
        template_placeholders = {}

        for table in self.doc.tables:
            for r, row in enumerate(table.rows):
                row_text = ""
                para_map = []  # (cell_idx, paragraph, full_text)
                for c, cell in enumerate(row.cells):
                    for para in cell.paragraphs:
                        ptext = "".join(run.text for run in para.runs)
                        if ptext:
                            row_text += ptext
                            para_map.append((c, para, ptext))

                if marker_prefix in row_text:
                    target_table = table
                    template_row_idx = r
                    # 提取该行中所有 marker 占位符
                    for c, para, ptext in para_map:
                        for m in self.pattern.finditer(ptext):
                            key = m.group(1)
                            if key.startswith(marker_prefix):
                                suffix = key[len(marker_prefix) + 1:]  # 去掉 "明细行_"
                                template_placeholders[suffix] = (c, para, m.start(), m.end())
                    break
            if target_table is not None:
                break

        if target_table is None or template_row_idx is None:
            return  # 没有找到标记行，静默跳过

        # 保存占位符→单元格映射
        placeholder_cell_map = {}
        for suffix, (c, _para, _start, _end) in template_placeholders.items():
            placeholder_cell_map[suffix] = c

        template_tr = target_table.rows[template_row_idx]._tr

        # 对每条数据，创建新行并移到模板行之前
        for item_idx, item in enumerate(data):
            new_row = target_table.add_row()
            # 将新行移到模板行之前
            template_tr.addprevious(new_row._tr)

            for suffix, cell_idx in placeholder_cell_map.items():
                value = item.get(suffix, "")
                if value is None:
                    value = ""
                if cell_idx >= len(new_row.cells):
                    continue  # 单元格索引越界（可能由于合并单元格导致）
                cell = new_row.cells[cell_idx]
                self._clear_cell(cell)
                if len(cell.paragraphs) == 0:
                    from docx.oxml import OxmlElement
                    p = OxmlElement('w:p')
                    cell._element.append(p)
                cell.paragraphs[0].add_run(str(value))

        # 删除模板行
        template_tr.getparent().remove(template_tr)

    def _clear_cell(self, cell):
        """清空单元格内容（保留一个空段落）。"""
        for para in cell.paragraphs:
            for run in para.runs:
                run._element.getparent().remove(run._element)
        # 确保至少有一个空段落
        if len(cell.paragraphs) == 0:
            from docx.oxml import OxmlElement
            p = OxmlElement('w:p')
            cell._element.append(p)

    def _replace_in_cell(self, cell, key: str, value: str):
        """在单个单元格中查找并替换占位符。"""
        full_key = "{{" + key + "}}"
        for para in cell.paragraphs:
            full_text = "".join(r.text for r in para.runs)
            if full_key in full_text:
                idx = full_text.index(full_key)
                # 使用通用的 run 映射替换
                run_info = []
                offset = 0
                for i, run in enumerate(para.runs):
                    t = run.text
                    run_info.append((i, t, offset))
                    offset += len(t)

                end = idx + len(full_key)
                segments = self._map_range_to_runs(idx, end, run_info)

                if not segments:
                    return

                if len(segments) == 1:
                    seg = segments[0]
                    r = para.runs[seg.run_index]
                    r.text = r.text[:seg.start_in_run] + value + r.text[seg.end_in_run:]
                else:
                    first_seg = segments[0]
                    last_seg = segments[-1]
                    first_run = para.runs[first_seg.run_index]
                    last_run = para.runs[last_seg.run_index]
                    first_run.text = (
                        first_run.text[:first_seg.start_in_run] +
                        value +
                        last_run.text[last_seg.end_in_run:]
                    )
                    for seg in segments[1:]:
                        r = para.runs[seg.run_index]
                        r.text = r.text[:seg.start_in_run] + r.text[seg.end_in_run:]
                self._merge_empty_runs(para)
                return

    def save(self, output_path: str):
        """保存文档到指定路径。"""
        if self.doc is None:
            raise RuntimeError("请先调用 load() 加载模板")
        output = Path(output_path)
        output.parent.mkdir(parents=True, exist_ok=True)
        self.doc.save(str(output))

    # ── 内部方法 ──────────────────────────────────────────────

    def _iter_all_paragraphs(self):
        """遍历文档所有段落：正文 + 表格 + 页眉页脚。"""
        # 正文段落
        for para in self.doc.paragraphs:
            yield para

        # 表格中的段落（含嵌套表格）
        for table in self.doc.tables:
            yield from self._iter_table_paragraphs(table)

        # 页眉页脚
        for section in self.doc.sections:
            if section.header:
                for para in section.header.paragraphs:
                    yield para
                for table in section.header.tables:
                    yield from self._iter_table_paragraphs(table)
            if section.footer:
                for para in section.footer.paragraphs:
                    yield para
                for table in section.footer.tables:
                    yield from self._iter_table_paragraphs(table)

    def _iter_table_paragraphs(self, table):
        """递归遍历表格（含嵌套表格）中的所有段落。"""
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    yield para
                for nested_table in cell.tables:
                    yield from self._iter_table_paragraphs(nested_table)

    def _find_in_paragraph(self, paragraph: Paragraph) -> List[Placeholder]:
        """在单个段落中查找占位符，处理跨 run 拆分问题。"""
        runs = paragraph.runs
        if not runs:
            return []

        # 构建 (run_index, text, cumulative_offset) 列表
        run_info = []
        offset = 0
        for i, run in enumerate(runs):
            text = run.text
            run_info.append((i, text, offset))
            offset += len(text)
        full_text = "".join(r.text for r in runs)

        results = []
        for m in self.pattern.finditer(full_text):
            key = m.group(1)
            start = m.start()
            end = m.end()
            segments = self._map_range_to_runs(start, end, run_info)
            is_image = key.endswith(self.image_suffix)
            results.append(Placeholder(
                key=key,
                paragraph=paragraph,
                full_span_start=start,
                full_span_end=end,
                segments=segments,
                is_image=is_image,
            ))
        return results

    def _map_range_to_runs(self, start: int, end: int, run_info: list) -> List[RunSegment]:
        """将全文偏移范围 [start, end) 映射回各个 run 的局部偏移。"""
        segments = []
        for run_idx, text, cum_offset in run_info:
            run_start = cum_offset
            run_end = cum_offset + len(text)

            if run_end <= start or run_start >= end:
                continue  # 此 run 与目标范围无交集

            local_start = max(start - run_start, 0)
            local_end = min(end - run_start, len(text))
            segments.append(RunSegment(
                run_index=run_idx,
                start_in_run=local_start,
                end_in_run=local_end,
            ))

        return segments

    def _replace_text_single(self, place: Placeholder, value: str):
        """替换单个 Placeholder 实例，尽可能保留原 run 格式。"""
        if not place.segments:
            return
        runs = place.paragraph.runs

        if len(place.segments) == 1:
            # 完整在一个 run 中：直接替换，天然保留格式
            seg = place.segments[0]
            run = runs[seg.run_index]
            run.text = (
                run.text[:seg.start_in_run] +
                value +
                run.text[seg.end_in_run:]
            )
        else:
            # 跨 run 拆分：文本集中到首 run，清空后续 run 的对应部分
            first_seg = place.segments[0]
            last_seg = place.segments[-1]
            first_run = runs[first_seg.run_index]
            last_run = runs[last_seg.run_index]

            # 首 run 承载完整替换结果（保留首 run 格式）
            first_run.text = (
                first_run.text[:first_seg.start_in_run] +
                value +
                last_run.text[last_seg.end_in_run:]
            )

            # 清空中间 run 的占位符部分（不合并空 run，避免影响其他占位符的 run 索引）
            for seg in place.segments[1:]:
                r = runs[seg.run_index]
                r.text = r.text[:seg.start_in_run] + r.text[seg.end_in_run:]

    def _insert_image_at_placeholder(self, place: Placeholder, image_source,
                                     width: float = None, height: float = None):
        """在占位符位置插入图片 run。"""
        if not place.segments:
            return
        runs = place.paragraph.runs
        first_seg = place.segments[0]
        last_seg = place.segments[-1]
        first_run = runs[first_seg.run_index]
        last_run = runs[last_seg.run_index]

        # 保留占位符前后的文本
        prefix = first_run.text[:first_seg.start_in_run]
        suffix = last_run.text[last_seg.end_in_run:]

        # 清除占位符在原 run 中的文本
        first_run.text = prefix
        for seg in place.segments[1:]:
            r = runs[seg.run_index]
            r.text = r.text[:seg.start_in_run] + r.text[seg.end_in_run:]
        # 多段情况下，suffix 统一由下方 trail_run 处理，此处清除 last_run 中的重复部分
        if len(place.segments) > 1:
            last_run.text = last_run.text[:last_seg.start_in_run]

        # 在占位符位置插入图片 run
        # 获取 first_run 的 XML 元素，图片 run 插入到其后
        first_run_element = first_run._element
        pic_run = place.paragraph.add_run()
        # python-docx run 默认追加到段落末尾，需要移动到 first_run 之后
        first_run_element.addnext(pic_run._element)

        if width is not None:
            width = Inches(width)
        if height is not None:
            height = Inches(height)

        if isinstance(image_source, (str, Path)):
            pic_run.add_picture(str(image_source), width=width, height=height)
        else:
            pic_run.add_picture(image_source, width=width, height=height)

        # 追加尾部文本
        if suffix:
            
            trail_run = place.paragraph.add_run(suffix)
            # 将 trail_run 移到 pic_run 之后
            pic_run._element.addnext(trail_run._element)

        self._merge_empty_runs(place.paragraph)

    def _merge_empty_runs(self, paragraph: Paragraph):
        """删除段落中文本为空的 w:r 元素（但保留含图片的 run）。"""
        p_element = paragraph._element
        for r in list(p_element.findall(qn('w:r'))):
            texts = r.findall(qn('w:t'))
            # 含图片、绘图等非文本内容的 run 不删除
            if r.findall(qn('w:drawing')) or r.findall(qn('w:pict')):
                continue
            if not texts or all(t.text in (None, "") for t in texts):
                p_element.remove(r)
