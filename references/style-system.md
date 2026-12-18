# 跨软件样式固化与快速样式库管理

在 macOS 或 Windows 版 Microsoft Word 与 WPS Office 之间打开同一份 `.docx` 时，排版漂移几乎都源于**主题字体引用**与**隐式默认属性**。本参考文档说明 `clean` 与 `style` 子命令的底层固化规则及完整参数。

## 1. 跨软件样式固化原理

1. **全面剥离主题字体属性**：移除 `word/styles.xml` 与 `word/document.xml` 中所有 `<w:rFonts>` 上的 `w:asciiTheme`、`w:hAnsiTheme`、`w:eastAsiaTheme`、`w:csTheme`。
2. **显式写全 `<w:rFonts>` 四元组**：显式写入 `w:ascii`、`w:hAnsi`、`w:eastAsia`、`w:cs` 及 `w:hint="eastAsia"`，例如中文设为 `宋体` 或 `黑体`，西文设为 `Times New Roman`。
3. **显式写入字号 `w:sz` 与 `w:szCs`**：以半磅为单位成对写入，例如小四 `12pt` 写作 `24`，四号 `14pt` 写作 `28`，三号 `16pt` 写作 `32`。
4. **显式写入行距与首行缩进**：
   - `<w:spacing w:before="..." w:after="..." w:line="360" w:lineRule="auto"/>`，其中 `240` 为单倍行距，`360` 为 1.5 倍行距。
   - `<w:ind w:firstLineChars="200" w:firstLine="480"/>`，表示 2 字符首行缩进并附 twip 回退值。
5. **同步精简快速样式库 `w:qFormat` 与 `w:latentStyles`**：
   - 为文档预设样式写入 `<w:qFormat/>` 与 `<w:uiPriority w:val="1..N"/>`，移除 `w:semiHidden` 与 `w:unhideWhenUsed`。
   - 在 `<w:latentStyles>` 中压制未使用的 Word 默认内置样式，包括 `Heading 4–9`、`Subtitle`、`Quote`、`Emphasis`、`Strong`、`No Spacing`、`List Paragraph`、`Book Title` 等。
   - 隐藏其余样式并裁剪未被引用的冗余自定义或 WPS 遗留样式。
6. **论文骨架模板样式提取与前页保护**：
   - 在 `clean` 清洗骨架模板或显式传 `--extract-styles` 时，清洗前自动扫描封面、声明、目录、摘要、图表题注、参考文献等语义区域的字体字号规范并固化到快速样式库，生成 `CoverTitle`、`CoverThesisTitle`、`CoverInfo`、`DeclarationTitle`、`DeclarationBody`、`TocTitle`、`AbstractTitle`、`AbstractBody`、`FigureTableCaption`、`ReferenceEntry` 等显式样式。
   - 更新 `Normal` 前先保护封面、声明、目录与页眉页脚段落的显式格式，防止修改正文默认缩进或行距导致前页分页漂移。

## 2. `style get` 检查样式库

```bash
python3 scripts/docx_tool.py style get input.docx [--scope gallery|used|all] [--name NAME] [--style-id ID] [--type paragraph|character|table|all] [--offset 0] [--limit 50]
```

重点关注以下返回字段：
- `defined_gallery_count`：已定义并固定到快速样式库的样式数。
- `latent_gallery_count`：仍在 `<w:latentStyles>` 中暴露的 Word 默认内置样式数，同步后应为 `0`。
- `theme_refs_in_styles`：残留主题字体引用数，固化后应为 `0`。

## 3. `style set` 定制样式与同步样式库

支持单样式 CLI 参数与批量 JSON `--spec` 两种方式，均可与 `--sync-gallery --prune-unused` 组合使用。

### 常用单样式 CLI 参数

| 类别 | 参数 | 说明 |
| :--- | :--- | :--- |
| 标识与继承 | `--name` / `--style-id` / `--based-on` / `--next-style` | 样式显示名、显式 ID、父样式与后续段落样式 |
| 字体与字形 | `--cn-font` / `--en-font` / `--size-pt` / `--bold true\|false` / `--italic true\|false` / `--color RRGGBB` | 显式字形与字体设置 |
| 段落排版 | `--alignment left\|center\|right\|both` / `--line-spacing` / `--line-spacing-pt` / `--line-rule auto\|exact\|atLeast` | 对齐与倍数或固定行距 |
| 间距与缩进 | `--space-before-pt` / `--space-after-pt` / `--first-line-chars` / `--hanging-pt` / `--left-indent-pt` | 单位为磅的段前段后间距，以及首行、悬挂与左缩进 |
| 分页与大纲 | `--page-break-before true\|false` / `--keep-next true\|false` / `--keep-lines true\|false` / `--outline-level 0..8\|none` | 段前分页、与下段同页与大纲级别 |
| 自动续号 | `--auto-number` / `--num-fmt` / `--num-level` / `--num-start` / `--num-suffix space\|tab\|nothing` / `--num-group` | 单级或多级共享编号组，传 `none` 可移除编号 |
| 样式库同步 | `--in-gallery true\|false` / `--ui-priority` / `--sync-gallery` / `--keep-gallery` / `--prune-unused` / `--hide-styles` / `--delete-styles` | 快速样式库白名单固定、隐藏与清理 |

### 批量 JSON 清单 Schema

通过 `--spec <file.json | ->` 传入：

```json
{
  "sync_gallery": true,
  "prune_unused": true,
  "keep_gallery_styles": ["Normal", "heading 1", "heading 2", "heading 3"],
  "hide_styles": [],
  "delete_styles": [],
  "styles": [
    {
      "name": "heading 1",
      "cn_font": "黑体",
      "en_font": "Times New Roman",
      "size_pt": 16,
      "bold": true,
      "alignment": "center",
      "line_spacing": 1.5,
      "space_before_pt": 12,
      "space_after_pt": 6,
      "first_line_chars": 0,
      "page_break_before": true,
      "keep_next": true,
      "outline_level": 0,
      "numbering": {
        "group": "thesis_h",
        "level": 0,
        "format": "decimal",
        "text": "%1",
        "start": 1,
        "suffix": "space"
      },
      "in_gallery": true,
      "ui_priority": 2
    },
    {
      "name": "heading 2",
      "cn_font": "黑体",
      "en_font": "Times New Roman",
      "size_pt": 14,
      "bold": true,
      "alignment": "left",
      "line_spacing": 1.5,
      "space_before_pt": 8,
      "space_after_pt": 4,
      "page_break_before": false,
      "keep_next": true,
      "outline_level": 1,
      "numbering": {
        "group": "thesis_h",
        "level": 1,
        "format": "decimal",
        "text": "%1.%2",
        "suffix": "space"
      },
      "in_gallery": true,
      "ui_priority": 3
    }
  ]
}
```

`numbering.format` 支持常用编号格式别名：`decimal`、`chineseCountingThousand`、`chinese`、`chineseLegalSimplified`、`upperRoman`、`lowerRoman`、`upperLetter`、`lowerLetter`、`bullet`、`none`。
