# HTZB Format — 公文格式刷

将 Word 文档按照公文排版标准自动格式化的工具。

## 功能

- 全文统一字体：仿宋三号 + Times New Roman
- 大标题：方正小标宋_GBK 二号，居中
- 一级标题：方正黑体_GBK（一、二、三…）
- 二级标题：方正楷体_GBK（（一）（二）…）
- 行距：固定值 29 磅
- 页边距：上 3.7 / 下 3.0 / 左 2.8 / 右 2.6 cm
- 首行缩进 2 字符（大标题除外）
- 表格：五号字、单倍行距、最小行高 0.7cm、外粗内细边框、均分列宽
- 标点替换：半角→全角，直引号→弯引号

## 安装

```bash
pip install python-docx
```

## 使用

### 命令行

```bash
# 单文件
python scripts/format_docx.py "文档.docx"

# 批量（整个目录）
python scripts/format_docx.py "文档目录/"
```

输出文件自动追加 `_已格式化` 后缀。

### 代码调用

```python
from scripts.format_docx import format_docx, process_file

# 格式化单个文件
format_docx("input.docx", "output.docx")

# 自动处理（支持 .doc/.docx）
success, message, output_path = process_file("input.docx")
```

## 格式规则

| 元素 | 中文字体 | 字号 | 对齐 |
|------|---------|------|------|
| 大标题 | 方正小标宋_GBK | 二号 (22pt) | 居中 |
| 一级标题 | 方正黑体_GBK | 三号 (16pt) | 首行缩进 |
| 二级标题 | 方正楷体_GBK | 三号 (16pt) | 首行缩进 |
| 正文 | 方正仿宋_GBK | 三号 (16pt) | 首行缩进 |
| 表格 | 方正仿宋_GBK | 五号 (10.5pt) | 见下方 |

表格特殊规则：单倍行距、行高最小 0.7cm、外框 1.5pt / 内框 0.5pt、首行居中加粗、数字右对齐、合计行居中加粗。

## 注意事项

- 方正字体需本机安装，未安装时回退到系统默认字体
- 仅识别一级和二级标题，三级（1. 2.）和四级（（1）（2））按正文处理
- 处理前建议备份原文件

## 依赖

- [python-docx](https://github.com/python-openxml/python-docx)
- [lxml](https://lxml.de/)（python-docx 依赖）
