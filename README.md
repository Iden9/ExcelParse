# ExcelParse - Excel 跨表查询工具

一个用于解析 Excel 表格并进行跨表查询的 Python 工具。支持用一张表的指定字段在另一张表中查询并返回指定字段。

## 功能特性

- 📊 **跨表查询**：类似 SQL JOIN，支持 left/right/inner/outer 连接
- 🔍 **VLOOKUP 查询**：类似 Excel VLOOKUP 功能
- ⚡ **SKU 快速查询**：根据 SKU编码 快速查询属性图链接
- 📁 **批量导出**：查询结果导出到 Excel 文件

## 安装

```bash
# 克隆项目
git clone https://github.com/your-username/ExcelParse.git
cd ExcelParse

# 创建虚拟环境
python -m venv venv
source venv/bin/activate  # Windows: venv\Scripts\activate

# 安装依赖
pip install -r requirements.txt
```

## 快速开始

### 1. 配置查询参数

编辑 `config.py` 文件：

```python
# 源表配置
SOURCE_FILE = "source.xlsx"
SOURCE_FIELD = "SKU编码"

# 目标表配置
TARGET_FILE = "target.xlsx"
TARGET_FIELD = "SKU商家编码"

# 返回字段
RETURN_FIELDS = ["SKU属性图链接"]

# 连接方式: left/inner/right/outer
JOIN_HOW = "left"
```

### 2. 运行跨表查询

```bash
python run.py
```

结果将保存到 `result.xlsx`。

### 3. 快速 SKU 查询

**交互式查询：**
```bash
python query_sku.py
```

**命令行查询：**
```bash
python query_sku.py SKU001 SKU002 SKU003
```

## 项目结构

```
ExcelParse/
├── config.py          # 配置文件
├── excel_parser.py    # 核心解析器类
├── run.py             # 批量查询执行脚本
├── query_sku.py       # SKU 快速查询工具
├── requirements.txt   # 依赖管理
└── README.md          # 项目文档
```

## API 使用

```python
from excel_parser import ExcelParser

parser = ExcelParser()

# 加载表
parser.load_excel("source.xlsx", alias="source")
parser.load_excel("target.xlsx", alias="target")

# 跨表查询
result = parser.query(
    source_table="source",
    source_field="SKU编码",
    target_table="target",
    target_field="SKU商家编码",
    return_fields=["SKU属性图链接"],
    how="left"
)

# 保存结果
parser.save_result(result, "output.xlsx")
```

## 依赖

- Python >= 3.8
- pandas >= 2.0.0
- openpyxl >= 3.1.0

## License

MIT License

