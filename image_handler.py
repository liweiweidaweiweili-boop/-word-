"""图片处理：支持文件路径模式和 xlsx 嵌入图片提取模式。"""

import io
import zipfile
import posixpath
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Optional, Dict, Tuple

from PIL import Image as PILImage


class ImageHandler:
    """统一管理图片提取、缩放和预处理。"""

    VALID_EXTENSIONS = {'.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tiff', '.tif', '.webp'}

    def __init__(self, image_mode: str = "auto", image_base_dir: str = "",
                 data_source_dir: str = ""):
        self.image_mode = image_mode
        self.image_base_dir = image_base_dir
        self.data_source_dir = data_source_dir
        self._embedded_cache: Dict[Tuple[int, int], io.BytesIO] = {}

    def get_image(self, cell_value, row: int, col: int) -> Optional[io.BytesIO]:
        """
        根据单元格值和行列获取图片。

        优先级：
        1. cell_value 是绝对路径 → 直接读取
        2. cell_value 是相对路径 → 依次尝试: base_dir, data_source_dir,
           data_source_dir 的上级目录, CWD
        3. cell_value 为空 → 从嵌入缓存按 (row, col) 查找
        """
        if cell_value and isinstance(cell_value, str):
            path = Path(cell_value)

            if path.is_absolute():
                candidates = [path]
            else:
                candidates = []
                if self.image_base_dir:
                    candidates.append(Path(self.image_base_dir) / path)
                if self.data_source_dir:
                    candidates.append(Path(self.data_source_dir) / path)
                    parent = Path(self.data_source_dir).parent
                    candidates.append(parent / path)
                candidates.append(path)  # CWD
                candidates = [c for c in candidates if c is not None]

            for candidate in candidates:
                if candidate.exists() and candidate.suffix.lower() in self.VALID_EXTENSIONS:
                    with open(candidate, 'rb') as f:
                        return io.BytesIO(f.read())

        # 嵌入模式或自动模式下回退到嵌入缓存
        if self.image_mode in ("embedded", "auto"):
            return self._embedded_cache.get((row, col))

        return None

    def preload_embedded_images(self, excel_path: str, sheet_name: Optional[str] = None):
        """解析 xlsx 内部 zip 结构，提取嵌入图片并匹配到单元格。"""
        path = Path(excel_path)
        if not path.exists():
            return

        # 确定 sheet 索引
        sheet_index = self._resolve_sheet_index(excel_path, sheet_name)

        # 使用 zipfile + XML 直接解析
        self._embedded_cache.update(
            self._extract_images_via_zip(excel_path, sheet_index)
        )

    # ── 图片缩放 ─────────────────────────────────────────────

    @staticmethod
    def normalize_image(image_data: io.BytesIO, max_width_inches=5.5, max_height_inches=4.0):
        """缩放图片到合理尺寸，返回 (stream, width_inches, height_inches)。"""
        dpi = 96
        max_w_px = max_width_inches * dpi
        max_h_px = max_height_inches * dpi

        img = PILImage.open(image_data)
        img_w, img_h = img.size

        # 按比例缩放
        scale = min(max_w_px / img_w, max_h_px / img_h, 1.0)
        new_w = int(img_w * scale)
        new_h = int(img_h * scale)

        if scale < 1.0:
            img = img.resize((new_w, new_h), PILImage.LANCZOS)

        output = io.BytesIO()
        fmt = img.format or 'PNG'
        if fmt.upper() == 'GIF':
            fmt = 'PNG'
        img.save(output, format=fmt)
        output.seek(0)

        return output, new_w / dpi, new_h / dpi

    # ── 内部：zip + XML 解析嵌入图片 ──────────────────────────

    def _resolve_sheet_index(self, excel_path: str, sheet_name: Optional[str]) -> int:
        """从 workbook.xml 获取 sheet 名称对应的索引（1-based）。"""
        with zipfile.ZipFile(excel_path, 'r') as z:
            if 'xl/workbook.xml' not in z.namelist():
                return 1

            wb_xml = z.read('xl/workbook.xml')
            root = ET.fromstring(wb_xml)

            ns = {
                's': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
                'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
            }

            sheets = root.findall('.//s:sheet', ns)
            if not sheet_name:
                return 1  # 默认第一个

            for i, sheet in enumerate(sheets, 1):
                if sheet.get('name') == sheet_name:
                    return i

            return 1

    def _extract_images_via_zip(self, excel_path: str, sheet_index: int) -> Dict[Tuple[int, int], io.BytesIO]:
        """通过 zipfile + XML 解析提取嵌入图片。"""
        result = {}

        ns = {
            'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
            'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
            'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
            'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
        }

        with zipfile.ZipFile(excel_path, 'r') as z:
            all_names = z.namelist()

            # drawing rels 路径: xl/drawings/_rels/drawing{i}.xml.rels
            drawing_rels_path = f'xl/drawings/_rels/drawing{sheet_index}.xml.rels'
            if drawing_rels_path not in all_names:
                # 尝试 drawing1.xml.rels
                drawing_rels_path = 'xl/drawings/_rels/drawing1.xml.rels'

            if drawing_rels_path not in all_names:
                return result

            # 建立 rId → target 映射
            rels_xml = z.read(drawing_rels_path)
            rels_root = ET.fromstring(rels_xml)
            rid_to_target = {}
            for rel in rels_root:
                rid = rel.get('Id')
                target = rel.get('Target')
                if rid and target:
                    rid_to_target[rid] = target

            # 对应的 drawing.xml
            drawing_path = drawing_rels_path.replace('_rels/', '').replace('.rels', '')
            if drawing_path not in all_names:
                return result

            drawing_xml = z.read(drawing_path)
            drawing_root = ET.fromstring(drawing_xml)

            # 遍历所有锚点（TwoCellAnchor 和 OneCellAnchor）
            for anchor_type in ('xdr:twoCellAnchor', 'xdr:oneCellAnchor'):
                for anchor in drawing_root.findall(f'.//{anchor_type}', ns):
                    # 提取位置
                    from_el = anchor.find('.//xdr:from', ns)
                    if from_el is None:
                        continue
                    col_el = from_el.find('./xdr:col', ns)
                    row_el = from_el.find('./xdr:row', ns)
                    if col_el is None or row_el is None:
                        continue
                    col = int(col_el.text)
                    row = int(row_el.text)

                    # 提取图片引用（可能在多个命名空间中）
                    blip = anchor.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
                    if blip is None:
                        # 尝试其他常见前缀
                        for prefix in ('a:', ''):
                            blip = anchor.find(f'.//{prefix}blip')
                            if blip is not None:
                                break
                    if blip is None:
                        continue

                    embed_id = blip.get(
                        '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'
                    )
                    if not embed_id or embed_id not in rid_to_target:
                        continue

                    target = rid_to_target[embed_id]  # e.g., "../media/image1.png"
                    # 规范化路径
                    image_path = posixpath.normpath(
                        posixpath.join('xl/drawings', target)
                    )

                    if image_path in all_names:
                        image_data = z.read(image_path)
                        result[(row, col)] = io.BytesIO(image_data)

        return result
