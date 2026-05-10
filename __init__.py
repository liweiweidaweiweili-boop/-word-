"""contract_generator — 批量合同生成器

从 Excel 读取供应商数据，填充 Word 合同模板，批量生成合同文件。
"""

from .generator import ContractGenerator
from .config import GeneratorConfig

__version__ = "1.0.0"
__all__ = ["ContractGenerator", "GeneratorConfig"]
