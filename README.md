# chatgpt_exercise

一个用于学习和练习的小仓库。

## Word 批量转 PDF 小工具（Python）

新增脚本：`word_to_pdf.py`，支持把 `.doc` / `.docx` 批量转换为 `.pdf`。

### 功能

- 支持输入多个 Word 文件
- 支持 `.doc` 和 `.docx`
- 输出统一为 PDF
- 可指定输出目录
- 已有同名 PDF 时可选择是否覆盖

### 依赖

该工具调用 LibreOffice 的 `soffice` 命令完成转换，请先安装 LibreOffice，并确保 `soffice` 在系统 `PATH` 中可用。

### 使用示例

```bash
python3 word_to_pdf.py a.doc b.docx c.docx
```

指定输出目录：

```bash
python3 word_to_pdf.py a.doc b.docx -o ./pdf_output
```

覆盖已有 PDF：

```bash
python3 word_to_pdf.py a.doc --overwrite
```

### 参数说明

- `inputs`：一个或多个 `.doc/.docx` 文件路径
- `-o, --output-dir`：输出目录（默认 `converted_pdf`）
- `--overwrite`：若目标 PDF 已存在则覆盖

### 图形界面版本（不用命令行）

新增脚本：`word_to_pdf_gui.py`。

启动方式：

```bash
python3 word_to_pdf_gui.py
```

界面支持：
- 点击选择多个 `.doc/.docx` 文件
- 选择输出目录
- 可勾选是否覆盖同名 PDF
- 点击“开始转换”后在窗口中查看日志
