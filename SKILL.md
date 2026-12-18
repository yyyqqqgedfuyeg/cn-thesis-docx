---
name: cn-thesis-docx
description: "Chinese and bilingual academic Word (.doc/.docx) workflow skill, tailored for Chinese undergraduate theses, proposals, and university templates. Use whenever working with Word theses, proposals, university templates, or formal Chinese/bilingual documents: converting legacy .doc files, cleaning school templates while preserving covers/margins/headers, locking fonts and syncing the Quick Style Gallery across Microsoft Word and WPS, inspecting outlines/tables/cross-page tables, batch-editing paragraphs and table cells with style inheritance, binding multilevel heading numbering and page breaks, scaling images to page content width, creating three-line or split continuation tables, inserting native bookmarks, REF cross-references, editable OMML formulas, anchored comments, or TOCs, refreshing Word fields, and exporting PDF via local Microsoft Word. Do not trigger for plain text drafting, translation, or non-Word deliverables."
license: MIT
compatibility: "Python 3.9+ (python-docx, lxml, Pillow, defusedxml, pypdf); local Microsoft Word on macOS or Windows (with pywin32) for .doc conversion, cross-page table probing, field refresh, and PDF export."
---

# 中文及中英双语学术论文 Word 处理指南

所有命令路径均相对于本技能根目录，统一通过唯一 CLI 入口 `scripts/docx_tool.py` 执行。所有写入类子命令均接受位置参数 `input` 与 `-o/--output`；支持 `--spec` 清单的命令同样可在 JSON 内指定 `input` 和 `output`，或通过 `-i`/`-o` 覆盖。

优先直接调用内置 CLI，不要临场手写一次性 XML 或 `python-docx` 脚本。手写脚本容易遗漏主题字体剥离、破坏封面表格与分节符，或向终端倾倒过长文本导致上下文膨胀。

## 核心工作原则

- **先按需探查，再动手修改**：先用 `inspect` 拉取单一目标或分页切片，通常先查 `--targets outline`，再按 `--section`、`--query` 或 `--offset/--limit` 下钻，避免一次性倾倒整篇正文或 `word/document.xml`。CLI 将单次 stdout 控制在 4,000 字符以内：分页查询会自动缩批并返回 `next_offset`；超限响应或报错详情则落盘至工作区报告目录并在返回值中给出 `report_path`。
- **合并写入，减少往返**：把封面字段填写、多段正文修改和表格写入合并到同一份 JSON 清单中由 `edit` 一次提交，既降低命令调用轮次，也保证段落索引按确定顺序生效。
- **显式固化样式，杜绝跨软件漂移**：Microsoft Word 与 WPS 对默认主题字体的映射规则不同。模板清洗或样式整理时应显式写死中英文字体、字号、行距和缩进，清除所有主题字体引用，并同步精简快速样式库 `<w:qFormat/>` 与 `<w:latentStyles>`，让文档在两款软件中保持一致版式。
- **动态元素优先于硬编码**：章节编号使用多级列表绑定标题样式，换页使用段前分页属性 `pageBreakBefore`，图表引用使用书签加 `REF` 域，公式使用原生可编辑 OMML，目录使用原生 `TOC` 域。这样后续增删正文时，编号、分页与目录页码都能自动联动。
- **以本机 Microsoft Word 渲染为准**：LibreOffice 在中文字体度量与分页上与 Word 存在偏差。跨页表格探测、域刷新和 PDF 导出均通过本机 Microsoft Word 完成；无需将每页转成图片反复目测，最终交付 `.docx` 及按需导出的 `.pdf` 由用户在 Word 中确认。

## 命令速查

| 阶段 | 命令 | 用途 |
| :--- | :--- | :--- |
| 转换与清洗 | `convert` / `clean` | `.doc` 转 `.docx`；清洗学校范本并固化跨软件样式与快速样式库 |
| 样式管理 | `style get` / `style set` | 检查样式库与主题残留；单个或批量定制样式、自动续号并同步样式库 |
| 查与改 | `inspect` / `edit` / `merge-runs` | 分页检查大纲、段落、表格与跨页表；批量增删改并继承样式；合并碎片 Run |
| 排版元素 | `numbering` / `image` / `table` | 标题多级编号与段前分页；按版心等比插图；建表、合并、三线表与续表拆分 |
| 学术元素 | `cross-ref` / `formula` / `comment` / `toc` | 书签与 `REF` 域；LaTeX 转原生 OMML；批注读写回复；原生目录域 |
| 本机 Word | `word refresh` / `word export-pdf` / `word open` | 刷新目录与引用域；导出 PDF；拉起本机 Word 预览 |

运行 `python3 scripts/docx_tool.py <command> --help` 可查看任一子命令的完整参数。

---

## 一、格式转换、模板清洗与样式管理

### 1. 旧版 `.doc` 转 `.docx`
旧版 `.doc` 为二进制格式，无法直接做精确 OpenXML 编辑；调用本机 Microsoft Word 转换可最大程度保留封面表格、页边距与样式定义：

```bash
python3 scripts/docx_tool.py convert template.doc -o converted.docx
```

### 2. 清洗学校范本并固化跨软件样式
需要把学校范本整理为可直接开写的干净空白模板时，直接将 `.doc` 或 `.docx` 传入 `clean`。传入 `.doc` 时工具会自动转换并在结束后清理临时文件：

```bash
python3 scripts/docx_tool.py clean template.doc -o clean_template.docx \
  --cn-font "宋体" --en-font "Times New Roman" --heading-cn-font "黑体" \
  --body-size-pt 12 --line-spacing 1.5 --first-line-chars 200
```

`--mode auto` 会自动识别两类常见范本：
- **表单型范本**：适用于开题报告等多表模板，保留封面、页边距、页眉页脚与表单框架，移除填写说明页、末尾范例及表格内占位提示文本，并固化核心样式。
- **完整论文骨架范本**：也可显式传 `--mode skeleton`。保留封面徽标与填写下划线、声明、原生目录域、分节符、页眉页脚及标题骨架；跨 Run 剥离括号内格式提示词与 `****`/`××××` 占位符，对带下划线的填写区以等宽空格维持下划线长度；清除示例占位表与示例图注；并在清洗前提取各区域样式一并固化到快速样式库。

凡是执行模板清洗或文档整理，工具都会同步清理 Word 快速样式库，隐藏 Word 默认冗余内置样式并裁剪未引用的自定义样式。清洗含目录域的骨架模板后，建议紧接执行 `word refresh` 同步目录缓存页码。范本结构特殊时，可先用 `inspect` 确认索引，再配合 `--drop-paragraphs`、`--clear-cells`、`--mode clear-body --keep-headings` 精确控制范围。

### 3. 检查与自定义样式库
通过 `style get` 检查当前快速样式库、主题字体残留与段落属性：

```bash
python3 scripts/docx_tool.py style get clean_template.docx --scope gallery
python3 scripts/docx_tool.py style get clean_template.docx --scope all --name "heading 1"
```

通过 `style set` 按规范自定义单个或批量样式，支持字体、字号、粗斜体、颜色、行距、段前段后、缩进、段前分页、单级或多级自动续号，并可同步精简快速样式库：

```bash
# 单样式定制示例
python3 scripts/docx_tool.py style set clean_template.docx -o styled.docx \
  --name "heading 1" --cn-font "黑体" --en-font "Times New Roman" \
  --size-pt 16 --bold true --alignment center \
  --line-spacing 1.5 --space-before-pt 12 --space-after-pt 6 --first-line-chars 0 \
  --page-break-before true --keep-next true --outline-level 0 \
  --auto-number "第%1章" --num-fmt chineseCountingThousand --num-level 0 --num-group thesis_h \
  --in-gallery true --ui-priority 2 --sync-gallery --prune-unused

# 批量 JSON 定制与样式库同步
python3 scripts/docx_tool.py style set clean_template.docx -o styled.docx --spec style_spec.json
```

完成后可用 `style get --scope gallery` 核验 `defined_gallery_count`、`latent_gallery_count` 与 `theme_refs_in_styles == 0`。样式固化字段与完整 JSON 清单语法见 [references/style-system.md](references/style-system.md)。

---

## 二、结构检查与批量编辑

### 4. 渐进式检查大纲、样式、段落与表格
长文档避免在单次调用中同时拉取多个大目标，例如把 `outline,styles,tables,sections` 拼在一起；应按需逐项下钻：

```bash
python3 scripts/docx_tool.py inspect clean_template.docx --targets outline --limit 40
python3 scripts/docx_tool.py inspect clean_template.docx --targets styles --offset 0 --limit 20
python3 scripts/docx_tool.py inspect clean_template.docx --targets paragraphs --section "系统架构设计" --offset 0 --limit 25
python3 scripts/docx_tool.py inspect clean_template.docx --query "研究背景"
python3 scripts/docx_tool.py inspect clean_template.docx --targets tables --offset 0 --limit 15
```

留意 `styles` 返回的实际 `style_id`：中文版 Word 文档的一级标题常为 `"1"` 而非 `"Heading1"`，后续写入标题段落时应按实际 `style_id` 指定。若旧文档底层 XML 被修订记录切碎导致关键词检索漏匹配，先执行一次 `merge-runs` 合并相邻同格式 Run：

```bash
python3 scripts/docx_tool.py merge-runs raw.docx -o merged.docx
```

### 5. 批量增删改段落与表单单元格
将封面填表、多段正文修改和章节增补写入同一份 JSON 清单并一次提交，`edit` 会自动克隆目标位置的段落属性与首个有效字符属性，避免样式丢失：

```bash
python3 scripts/docx_tool.py edit clean_template.docx -o thesis.docx --spec - <<'EOF'
{
  "operations": [
    {"op": "set_cell_text", "table_index": 0, "row": 4, "col": 1, "text": "毕业设计题目"},
    {"op": "set_cell_text", "table_index": 1, "row": 1, "col": 0, "paragraphs": ["第一段正文", "第二段正文"]},
    {"op": "replace_paragraph", "target": {"contains": "待替换锚点"}, "text": "替换后的正文"}
  ]
}
EOF
```

完整的 `inspect` 选项、输出信封规则及 `edit` 全部 8 种操作语法见 [references/cli-protocol.md](references/cli-protocol.md)。

---

## 三、章节编号、图片与表格排版

### 6. 标题多级列表与段前自动分页
为 1–3 级标题绑定原生多级列表，并对指定级别标题开启段前分页，工具会自动清理标题前的多余空回车：

```bash
python3 scripts/docx_tool.py numbering thesis.docx -o numbered.docx --levels 3 --page-break-levels 1
```

### 7. 按版心宽度等比缩放插图
自动读取当前节的页面可用版心宽度并按比例缩放图片，同时清零图片段落的首行缩进，确保图片与图注真正居中且不溢出页边距：

```bash
python3 scripts/docx_tool.py image numbered.docx -o with_img.docx \
  --image arch.png --caption "图 2-1 系统总体架构图" --after-contains "系统架构" --max-width-ratio 0.95
```

多张图片可通过 `--spec images.json` 批量插入。

### 8. 表格创建、合并、三线表与跨页拆分续表
通过 `table` 一次提交建表、单元格合并、填文或插图、学术三线表与跨页续表拆分清单：

```bash
python3 scripts/docx_tool.py table with_img.docx -o with_table.docx \
  --style-preset three_line --spec table_ops.json
```

排查既有文档是否存在未拆分的跨页表格时，先运行内置 Microsoft Word 分页探测：

```bash
python3 scripts/docx_tool.py inspect thesis.docx --targets cross-page-tables
```

若 `unsplit_cross_page_count == 0`，说明在 Word 排版下无需拆表；若检出未拆分跨页表，按返回的 `suggested_split_after_row` 提交 `split_table` 清单。工具会自动沿用文档既有“续表”段落格式、插入带段前分页的续表标题、复制原表头并修复跨行 `vMerge` 边界。复杂表格与批量插图清单见 [references/layout-and-tables.md](references/layout-and-tables.md)。

---

## 四、交叉引用、公式、批注与目录

### 9. 书签与动态 `REF` 域交叉引用
先为图注、表题或标题添加书签，再在正文引用处写入原生 `REF` 域，工具会自动开启文档打开时更新域：

```bash
python3 scripts/docx_tool.py cross-ref with_table.docx -o with_ref.docx --spec ref_ops.json
```

### 10. 原生可编辑 OMML 公式
将 LaTeX 数学表达式转为 Word 原生可编辑 OMML 公式，支持单条 `--latex` 或批量 `--spec`：

```bash
python3 scripts/docx_tool.py formula with_ref.docx -o with_eq.docx \
  --latex "L = \frac{1}{N}\sum_{i=1}^{N}(y_i - \hat{y}_i)^2" --number "(2-1)" --after-contains "核心模块"
```

### 11. 审阅批注读写与回复
Word 批注涉及多个关联 XML 文件与正文起止锚点，使用 `comment` 子命令一次性维护完整结构：

```bash
python3 scripts/docx_tool.py comment read reviewed.docx
python3 scripts/docx_tool.py comment reply reviewed.docx -o replied.docx --parent 0 --author "作者名" --text "已按建议补充"
python3 scripts/docx_tool.py comment add reviewed.docx -o commented.docx --target-contains "关键词" --author "评审人" --text "请补充说明"
```

### 12. 原生目录域
在封面页之后插入原生 `TOC` 域并开启打开自动更新，页码交由 Word 排版引擎动态计算：

```bash
python3 scripts/docx_tool.py toc replied.docx -o with_toc.docx --title "目  录" --levels "1-3" --after-index 13
```

交叉引用、批量公式、批注与目录的完整清单语法见 [references/academic-elements.md](references/academic-elements.md)。

---

## 五、域刷新、PDF 导出与本机预览

排版收尾时，通过本机 Microsoft Word 刷新全部目录与 `REF` 域、导出 `.pdf` 或打开预览，确保交付的 `.docx` 与 `.pdf` 页码一致：

```bash
python3 scripts/docx_tool.py word refresh with_toc.docx
python3 scripts/docx_tool.py word export-pdf with_toc.docx -o final_thesis.pdf
python3 scripts/docx_tool.py word open with_toc.docx
```

Windows 端首次启用 COM 桥接排查见 [references/windows-word-setup.md](references/windows-word-setup.md)。

---

## 参考文档导航

按需加载以下参考文档，不必提前全部读取：

- [references/cli-protocol.md](references/cli-protocol.md)：需要查阅 `--metrics-log`、`--report-dir`、JSON 输出信封、`inspect` 完整参数或 `edit` 全部操作清单时阅读。
- [references/style-system.md](references/style-system.md)：需要核对跨软件样式固化规则、快速样式库同步细节或编写 `style set` 批量 JSON 清单时阅读。
- [references/layout-and-tables.md](references/layout-and-tables.md)：需要编写多图批量清单、复杂表格合并/插图/三线表或跨页续表拆分清单时阅读。
- [references/academic-elements.md](references/academic-elements.md)：需要编写 `cross-ref`、`formula` 批量清单、批注或 `toc` 详细参数时阅读。
- [references/windows-word-setup.md](references/windows-word-setup.md)：在 Windows 环境首次配置或排查 Microsoft Word COM 桥接时阅读。
