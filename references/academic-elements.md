# 学术元素协议：交叉引用、公式、批注与目录

本参考文档说明 `cross-ref`、`formula`、`comment` 与 `toc` 四个子命令的完整参数与 JSON 清单语法。

## 1. `cross-ref` 原生书签与动态 `REF` 域

通过 `--spec <file.json | ->` 提交操作清单：

```bash
python3 scripts/docx_tool.py cross-ref in.docx -o out.docx --spec ref_ops.json
```

```json
{
  "operations": [
    {
      "op": "add_bookmark",
      "target": {"contains": "图 2-1 系统总体架构图"},
      "bookmark_name": "fig_arch"
    },
    {
      "op": "insert_ref",
      "target": {"contains": "系统整体架构如"},
      "bookmark_name": "fig_arch",
      "prefix_text": "（详见",
      "suffix_text": "）",
      "switches": "\\h",
      "display_text": "图 2-1"
    }
  ]
}
```

- 书签名须符合 Word 命名规则：`^[A-Za-z_][A-Za-z0-9_]{0,39}$`。
- 执行后自动在 `word/settings.xml` 中启用 `<w:updateFields w:val="true"/>`。

## 2. `formula` 原生可编辑 OMML 公式

- 单条公式默认写入居中展示 `<m:oMathPara>`，附加 `--inline` 可写入行内 `<m:oMath>`：
  ```bash
  python3 scripts/docx_tool.py formula in.docx -o out.docx \
    --latex "L = \frac{1}{N}\sum_{i=1}^{N}(y_i - \hat{y}_i)^2" \
    --number "(2-1)" --after-contains "核心模块"
  ```
- 批量公式清单通过 `--spec <file.json | ->` 传入：
  ```json
  {
    "formulas": [
      {
        "latex": "\\mathcal{L} = \\frac{1}{N}\\sum_{i=1}^{N}(y_i - y_i^*)^2",
        "number": "(2-1)",
        "after": {"contains": "损失函数"}
      },
      {
        "latex": "f(x) = \\sqrt{x^2 + \\alpha}",
        "display": true
      }
    ]
  }
  ```

支持的 LaTeX 语法包括分式 `\frac{a}{b}`、根号 `\sqrt{x}`、求和 `\sum`、求积 `\prod`、积分 `\int`、上下标 `x_i^2`、希腊字母 `\alpha` 至 `\omega` 与 `\Delta`、`\Sigma` 等，以及常用数学运算符 `\pm`、`\times`、`\le`、`\ge`、`\neq`、`\approx`、`\infty`、`\cdot`、`\partial`、`\nabla`、`\to` 等。

## 3. `comment` 审阅批注读写与回复

- 批量读取所有批注、回复层级及锚定段落位置：
  ```bash
  python3 scripts/docx_tool.py comment read reviewed.docx
  ```
- 新增锚定批注，`--target-contains` 与 `--target-index` 二选一：
  ```bash
  python3 scripts/docx_tool.py comment add in.docx -o out.docx \
    --target-contains "关键词" --author "评审人" --initials "R" --text "请补充说明"
  ```
- 回复已有批注，自动锚定至父批注所在段落并写入线程关系：
  ```bash
  python3 scripts/docx_tool.py comment reply in.docx -o out.docx \
    --parent 0 --author "作者" --initials "A" --text "已按建议补充"
  ```

## 4. `toc` 原生 Word 目录域

```bash
python3 scripts/docx_tool.py toc in.docx -o out.docx \
  --title "目  录" --levels "1-3" [--after-index N | --after-contains "..."] [--no-page-break]
```

插入带 `w:dirty="true"` 的原生 `TOC \o "1-3" \h \z \u` 域，并启用 `<w:updateFields w:val="true"/>`。执行后配合 `word refresh` 即可由本机 Microsoft Word 计算并缓存真实页码。
