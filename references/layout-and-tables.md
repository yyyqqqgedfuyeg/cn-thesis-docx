# 章节编号、插图与表格排版协议

本参考文档说明 `numbering`、`image`、`table` 子命令以及基于本机 Word 的跨页表格探测协议。

## 1. `numbering` 多级标题编号与段前分页

为文档标题样式绑定 Word 原生多级编号 `%1`、`%1.%2`、`%1.%2.%3` 等，自动适配中文 Word 本地化样式编号 `1`/`2`/`3` 与英文 `Heading1`/`Heading2`/`Heading3`，并对指定级别标题设置 `<w:pageBreakBefore/>`、清理标题前的冗余空回车：

```bash
python3 scripts/docx_tool.py numbering in.docx -o out.docx --levels 3 --page-break-levels 1
```

> 提示：通过 `edit` 新增标题段落时，请使用 `inspect --targets styles` 返回的实际 `style_id`，例如 `"1"` 或 `"Heading1"`。

## 2. `image` 按版心宽度等比缩放插图

根据所在节的页宽与左右页边距计算可用版心，自动等比缩放图片，保证宽度不超过 `content_width * max_width_ratio`，其中 `max_width_ratio` 默认为 `0.95`，且高度不超过 `0.85 * content_height`，同时清除图片段落首行缩进。

批量清单通过 `--spec <file.json | ->` 传入：

```json
{
  "images": [
    {
      "image": "/path/to/wide_arch_diagram.png",
      "caption": "图 1-1 系统总体架构图",
      "after": {"contains": "系统架构"},
      "align": "center",
      "max_width_ratio": 0.95
    }
  ]
}
```

## 3. `table` 建表、合并、插图、三线表与续表拆分

通过 `--spec <file.json | ->` 提交 `"operations"` 清单，可选全局默认预设 `--style-preset default|grid|three_line`：

| `op` | 字段 | 行为说明 |
| :--- | :--- | :--- |
| `create_table` | `rows` 二维数组或 `num_rows`/`num_cols`；可选 `after`、`caption`、`header_rows` 默认 `1`、`style_preset` 可选 `default`/`grid`/`three_line` | 创建满版心宽度表格，写入显式列宽 `tcW`，为表头行设置 `<w:tblHeader/>`，为数据行设置 `<w:cantSplit/>` |
| `merge_cells` | `table_index`、`start_row`、`start_col`、`end_row`、`end_col`；可选 `text` | 合并矩形单元格区域，并可选写入统一清理后的文本 |
| `set_cell` | `table_index`、`row`、`col`；可选 `text`、`image` | 写入单元格文本，或按目标列宽等比缩放插入单元格图片 |
| `split_table` | `table_index`、`split_after_row`；可选 `header_rows` 默认 `1`、`continuation_label` 默认 `"续表"`、`page_break_before` 默认 `true`、`inherit_continuation_style` 默认 `true`、`style_source_index` | 在 `split_after_row` 后将原表拆为两张独立表格，插入带段前分页的续表标题；优先克隆文档既有“续表”段落样式，无既有续表时居中；同时修复跨行 `vMerge` 边界并完整复制表头行 |

### 跨页表格拆分示例清单

```json
{
  "operations": [
    {
      "op": "split_table",
      "table_index": 2,
      "split_after_row": 8,
      "header_rows": 1,
      "continuation_label": "续表 2-1 实验参数对比",
      "page_break_before": true,
      "inherit_continuation_style": true
    }
  ]
}
```

## 4. 本机 Word 跨页表格探测

对既有文档执行拆表前，先运行本机 Microsoft Word 渲染探测：

```bash
python3 scripts/docx_tool.py inspect thesis.docx --targets cross-page-tables
```

该探测通过本机 Microsoft Word 导出临时 PDF，基于实际 Word 分页检测每张表的起止页码，避免 LibreOffice 中文字体度量漂移带来的误判，并提取既有“续表”段落的样式元数据：
- 若 `unsplit_cross_page_count == 0`：直接返回精简摘要，不写入多余报告文件；如需全表明细可附加 `--detail`。
- 若检出未拆分跨页表：返回每张表的 `suggested_split_after_row`，同时将全表逐项明细写入 `detail_report_path`。
