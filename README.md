# PPTDSL - PowerPoint DSL Converter

一个用于 PowerPoint (.pptx) 文件与结构化数据格式之间双向转换的 DSL 工具。

## 功能特性

- **双向转换**: 支持 PPTX ↔ JSON 的完整双向转换
- **高保真度**: 保留文本、布局、媒体、样式等；支持**主题色与亮度**的解析与还原；**幻灯片尺寸**以 EMU 存储，往返无损
- **混合解析**: 结合 python-pptx 与直接 XML 解析，确保完整功能覆盖
- **结构化输出**: 生成易于分析和处理的 JSON 格式

## 快速开始

### 1. 创建虚拟环境并安装

```bash
# 创建虚拟环境
python -m venv venv

# 激活虚拟环境
# macOS/Linux:
source venv/bin/activate
# Windows:
# venv\Scripts\activate

# 安装项目
pip install -e .
```

### 2. 运行示例

项目自带示例 PowerPoint 文件，可直接测试：

```bash
# 将 PPTX 转换为 JSON
pptdsl convert examples/TAPEX.pptx output.json

# 从 JSON 重建 PPTX
pptdsl build output.json rebuilt.pptx

# 使用原文件作模板，保留母版/版式，还原度更好（推荐）
pptdsl build output.json rebuilt.pptx -t examples/TAPEX.pptx
```

### 3. 验证安装

运行测试套件确认一切正常：

```bash
# 安装开发依赖
pip install -e ".[dev]"

# 运行测试
pytest
```

若看到 "16 passed"，说明安装成功。

## 安装

```bash
pip install -e .
```

开发模式安装（含测试、格式化等依赖）：

```bash
pip install -e ".[dev]"
```

## 使用方法

### 命令行

```bash
# PPTX 转 JSON
pptdsl convert input.pptx output.json

# JSON 转 PPTX
pptdsl build input.json output.pptx

# 使用模板 PPTX（保留母版与版式，提高还原度）
pptdsl build input.json output.pptx -t template.pptx
```

### Python API

```python
import json
from pptdsl import PPTXParser, PPTXBuilder

# 解析 PPTX
parser = PPTXParser("presentation.pptx")
dsl_data = parser.parse()

# 保存为 JSON
with open("output.json", "w", encoding="utf-8") as f:
    json.dump(dsl_data, f, indent=2, ensure_ascii=False)

# 从 DSL 重建 PPTX
with open("output.json", encoding="utf-8") as f:
    dsl_data = json.load(f)
builder = PPTXBuilder(dsl_data)
builder.build("output.pptx")

# 使用模板以保留母版/版式（推荐）
builder = PPTXBuilder(dsl_data, template_path="presentation.pptx")
builder.build("rebuilt.pptx")
```

### DSL 数据要点

- **颜色**: 支持 RGB（`rgb: "#RRGGBB"`）与主题色（`theme_color` + `brightness`），解析与还原均支持
- **尺寸与位置**: 形状使用 EMU（English Metric Units）；幻灯片尺寸在 `slide_size` 中除 `width`/`height`（英寸）外，可选包含 `width_emu`/`height_emu` 用于无损往返

## 还原度对比

- 建议使用 `-t`/`template_path` 指定原 PPTX 作为模板，以保留母版与版式
- 在项目根目录执行 `python scripts/compare_pptx.py` 可对比原始与重建 PPT（需已生成根目录下的 `rebuilt.pptx`）

## 项目结构

```
PPTDSL/
├── src/pptdsl/          # 核心库
│   ├── __init__.py
│   ├── parser/          # PPTX 解析器
│   ├── builder/         # PPTX 构建器
│   ├── schema/          # DSL 数据结构定义
│   ├── xml_parser/      # 直接 XML 解析
│   └── cli.py           # 命令行接口
├── scripts/
│   └── compare_pptx.py  # 原始 vs 重建 PPT 对比
├── tests/               # 测试
├── examples/            # 示例（TAPEX.pptx、create_presentation.py）
├── pyproject.toml
└── README.md
```

## 开发

运行测试：

```bash
pytest
```

代码格式化：

```bash
black src tests
ruff check src tests
```

类型检查：

```bash
mypy src
```

## License

MIT
