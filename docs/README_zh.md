<h1 align="center">Docxnote</h1>

<p align="center">
  <a href="https://www.python.org/downloads/"><img src="https://img.shields.io/badge/python-3.12+-blue.svg?style=for-the-badge&logo=python" alt="Python 3.12+"></a>
  <a href="../LICENSE"><img src="https://img.shields.io/badge/license-Apache%202.0-blue.svg?style=for-the-badge" alt="License: Apache 2.0"></a>
  <a href="https://pypi.org/project/docxnote/"><img src="https://img.shields.io/pypi/v/docxnote.svg?style=for-the-badge&logo=pypi&logoColor=white&label=pypi" alt="PyPI version"></a>
  <a href="https://github.com/touken928/docxnote/stargazers"><img src="https://img.shields.io/github/stars/touken928/docxnote?style=for-the-badge&color=yellow&logo=github" alt="GitHub stars"></a>
</p>

<p align="center">
  基于段落纯文本和字符偏移，读取与添加 Word 批注。
  运行时仅依赖 <code>lxml</code>。
</p>

<p align="center">
  <a href="../README.md">English</a> · <a href="#api-参考">API 参考</a> · <a href="#开发与测试">开发与测试</a>
</p>

## 安装

```bash
pip install docxnote
# 或在 uv 项目中：
uv add docxnote
```

## 快速开始

```python
from docxnote import DocxDocument

with DocxDocument.open("input.docx", keep_comments=True) as doc:
    for paragraph in doc.paragraphs:
        if paragraph.text:
            paragraph.comment("请检查这段表述", author="reviewer")
            break
    doc.save("reviewed.docx")
```

如需直接处理内存字节，可使用 `DocxDocument.parse(data, keep_comments=True)` 与 `doc.render()`。

## API 参考

### `DocxDocument`

| 成员 | 返回值 | 说明 |
| --- | --- | --- |
| `DocxDocument.open(source, *, keep_comments=False)` | `DocxDocument` | 从文件路径（`str \| PathLike`）或可随机访问的二进制流（`IO[bytes]`）打开，支持 `with` 上下文；未改动媒体在保存/渲染前保留在磁盘或源流中。 |
| `DocxDocument.parse(docx_bytes, *, keep_comments=False)` | `DocxDocument` | 从内存 `bytes` 解析 DOCX。 |
| `doc.blocks` | `tuple[Paragraph \| Table, ...]` | 缓存的正文块级元素元组，按文档顺序展开 `w:sdt` 块级内容控件。 |
| `doc.paragraphs` | `tuple[Paragraph, ...]` | 缓存的全文段落元组（含表格、嵌套表格与内容控件，合并单元格仅访问一次）。 |
| `doc.resolve(path)` | `Paragraph \| Table \| Cell \| Comment` | 按规范路径定位对象；语法/结构非法抛 `ValueError`，目标不存在抛 `LookupError`。 |
| `doc.comments()` | `tuple[Comment, ...]` | 按文档顺序返回全部锚定批注（读取前自动落盘待写入锚点）。 |
| `doc.add_comment(text, author="docxnote", *, date=None)` | `int` | 仅分配 ID 并写入批注正文，不创建段落锚点（不出现在 `doc.comments()` 中）。 |
| `doc.save(target)` | `None` | 落盘锚点并流式写入文件路径或可写 `IO[bytes]`；写回 `open()` 同一路径时通过同目录临时文件原子替换并重开句柄。 |
| `doc.render()` | `bytes` | 落盘锚点并返回序列化后的 DOCX `bytes`。 |
| `doc.close()` | `None` | 关闭底层归档句柄（可重复调用；不会关闭调用方传入的流对象）。 |

### `Paragraph`

| 成员 | 返回值 | 说明 |
| --- | --- | --- |
| `paragraph.path` | `str` | 规范地址（如 `"p:0"`、`"t:0/r:1/c:2/p:0"`）。 |
| `paragraph.text` | `str` | 宿主段落纯文本，保留 `\n`、`\t`，包含超链接与行内内容控件。 |
| `paragraph.comment(text, start=0, end=None, *, author="docxnote", date=None)` | `Comment` | 为 `paragraph.text` 的 Python 切片 `[start, end)` 添加批注；无文本 run 的段落抛 `ValueError`。 |
| `paragraph.comments` | `tuple[Comment, ...]` | 当前段落的锚定批注快照，按 `commentRangeStart` XML 顺序排列（嵌套时外层在前）。 |

### `Comment`

不可变 dataclass（`from docxnote import Comment`）：

| 字段 | 类型 | 说明 |
| --- | --- | --- |
| `paragraph` | `Paragraph` | 所属段落（`comment.paragraph.text[c.start:c.end]` 为被批注文本）。 |
| `path` | `str` | 批注路径（`"<paragraph_path>#<id>"`）。 |
| `start`, `end` | `int` | 基于 `paragraph.text` 的左闭右开字符区间 `[start, end)`。 |
| `text`, `author` | `str` | 批注正文与作者。 |
| `date` | `datetime \| None` | 解析自 `w:date` 并保留源时区（缺失、空白或非法时为 `None`）。 |

### `Table` 与 `Cell`

| 成员 | 返回值 | 说明 |
| --- | --- | --- |
| `table.path` | `str` | 表格规范地址（如 `"t:0"`、`"t:0/r:0/c:1/t:0"`）。 |
| `table.shape` | `tuple[int, int]` | 基于 `tblGrid` 的逻辑尺寸 `(行数, 列数)`（含省略列）。 |
| `table[row, col]` | `Cell` | 合并区域返回原点 `Cell`，`gridBefore`/`gridAfter` 省略坐标返回合成空 `Cell`。 |
| `cell.path` | `str` | 合并原点地址（如 `"t:0/r:1/c:2"`）。 |
| `cell.blocks` | `tuple[Paragraph \| Table, ...]` | 单元格内缓存的块级元素元组（合成空单元格为 `()`）。 |
| `cell.bounds` | `tuple[int, int, int, int]` | 左闭右开逻辑边界 `(top, left, bottom, right)`。 |

## 路径规则

每个 `Paragraph`、`Table`、`Cell`、`Comment` 都拥有严格的规范 `path`（从 0 编号，段落与表格分别计数，不接受多余空白或空斜杠段）：

- `p:N` / `t:N`：当前层级的第 N 个段落或表格
- `t:N/r:R/c:C`：`(R, C)` 单元格（合并区域解析到原点单元格）
- `t:N/r:R/c:C/p:M`：单元格内段落（支持嵌套表格递归）
- `<paragraph_path>#<id>`：段落上 Word `w:id` 对应的批注

```python
para = doc.resolve("p:0")
cell = doc.resolve("t:0/r:1/c:2")
comment = doc.resolve("t:0/r:1/c:2/p:0#3")
```

同一文档内 `Paragraph`、`Table`、`Cell` 均为规范单例（`doc.resolve(p.path) is p`）。

## 行为约定与限制

- **批注保留策略**：默认 `keep_comments=False` 会剥离原有锚点、批注部件及其 `.rels`；`keep_comments=True` 原样保留已有批注 XML 元数据、自定义批注部件路径与关系，新 ID 从已有最大值之后分配。
- **切片与时间**：`paragraph.comment()` 遵循 Python 切片语义（反转区间收敛到规范化 `start` 的零长度范围）。新建批注以 UTC（`…Z`）写入 `w:date`；无时区 `datetime` 按 UTC 解释，`date=None` 取带时区的当前本地时间。
- **文本框隔离**：run 内嵌文本框在保存/渲染时原样保留，但不计入 `paragraph.text`、字符偏移、`blocks` 或 `paragraphs`。
- **单段范围限制**：`paragraph.comments`、`doc.comments()`、`doc.resolve("...#id")` 遇到跨段或未闭合范围会抛出 `UnsupportedCommentRangeError`（`ValueError` 子类）；`parse()`、`open()`、`render()`、`save()` 则原样透传这类 XML。
- **ZIP 与流式拷贝**：`save()` 对大体积未修改条目按块流式拷贝，并保留原 `compress_type`（已压缩媒体保持 `ZIP_STORED`）。
- **线程安全**：单个 `DocxDocument` 内部通过共享锁串行化访问；已缓存的结构元组（`blocks`、`paragraphs`）与只读属性（`path`、`shape`、`bounds`）可安全并发读取。如需并行处理，请使用独立实例。

## 开发与测试

```bash
uv sync --dev
uv run pytest
uv run pre-commit run --all-files
```

仓库约定见 [AGENTS.md](../AGENTS.md)。
