# <img src="assets/logo.svg" alt="cn-thesis-docx" width="32" /> cn-thesis-docx 国内本科毕业论文 Word 处理技能

<p align="left">
  <img src="https://img.shields.io/badge/Agent_Skill-Claude_Code_%7C_Antigravity_%7C_Codex-2563EB?style=flat-square" alt="Agent Skill" />
  <img src="https://img.shields.io/badge/Python-3.9%2B-3776AB?style=flat-square" alt="Python 3.9+" />
  <img src="https://img.shields.io/badge/Platform-macOS_%7C_Windows-475569?style=flat-square" alt="Platform" />
  <img src="https://img.shields.io/badge/Office-Microsoft_Word_%7C_WPS-1E40AF?style=flat-square" alt="Office" />
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-16A34A?style=flat-square" alt="MIT License" /></a>
</p>

cn-thesis-docx 技能面向国内高校本科毕业论文和开题报告的排版任务，适用于 Claude Code、Antigravity、Codex 等支持技能加载的 Agent。

## 解决的问题

国内高校通常要求本科毕业论文提交 `.docx` 文件，并以 Microsoft Word 中的实际排版为审阅和打印标准。作者在 Microsoft Word 中手动排版时常遇到以下问题：

- 学校提供的旧版模板把大量填写说明、星号、空行和示例表格与封面、目录、页眉等关键内容混杂在一起，手动逐项甄别和清理非常琐碎麻烦。
- 论文每次按格式要求改动时，修改正文内容后往往还要重新调整版式细节。遇到难调的排版规则，对 Microsoft Word 熟练度不高的同学很容易出现频繁返工。
- 长表格跨页后需要手动拆分，并补齐表头和续表标题。
- 论文定稿前通常要经过多轮修改，纯手工操作无法把每一轮的改稿和排版自动化，作者每次修改都要重复核对批注并重整格式。

cn-thesis-docx 技能让 Agent 直接调用内置脚本处理上述步骤，把每一轮修改和格式调整自动化。作者可以把时间留给论文内容，减少重复调格式的工作量。

## 适用场景

安装 cn-thesis-docx 技能后，作者直接向 Agent 发送中文指令即可完成以下工作：

- 将学校发布的 `.doc` 或 `.docx` 模板整理为空白模板，保留封面、页边距、页眉页脚和填写下划线，同时显式写入中英文字体和样式库。
- 批量填写封面表格并改写正文章节，自动继承原模板的字体、字号、行距和首行缩进。
- 自动配置标题多级编号、章前分页、按页面版心缩放的图片、三线表和跨页续表。
- 插入原生可编辑公式、动态图表交叉引用和原生目录，读取并回复导师批注，最后调用本机 Microsoft Word 刷新页码并导出 PDF。

## 评测对比

我们在 `eval/` 中设计了 11 组本科论文对照任务，让加载 cn-thesis-docx 技能的 Agent 与未加载 cn-thesis-docx 技能的 Agent 处理同一批学校模板和论文草稿。

| 指标 | 加载 cn-thesis-docx 技能 | 未加载 cn-thesis-docx 技能 | 对比变化 |
| :--- | ---: | ---: | ---: |
| 全部通过用例 | 10 / 11 | 6 / 11 | 多通过 4 组 |
| 检查项总通过数 | 53 / 55 | 49 / 55 | 多通过 4 项 |
| 平均通过率 | 96.4% | 87.3% | 高 9.1 个百分点 |
| 平均单题耗时 | 97.5 秒 | 227.8 秒 | 缩短 57.2% |
| 平均 Token 消耗 | 75.4 万 | 140.6 万 | 减少 46.3% |
| 平均工具调用 | 21.5 次 | 28.1 次 | 减少 23.3% |

对比结果体现出两项主要优势：

- **执行步骤更少，耗时更低。** 未加载 cn-thesis-docx 技能的 Agent 往往需要现场编写一次性脚本并反复调试，还会把整篇文档 XML 输出到终端，拖慢处理速度。加载 cn-thesis-docx 技能后，Agent 按需分页读取文档片段并一次性批量提交修改，减少了试错轮次、运行耗时和上下文占用。
- **排版结果更稳定，返工更少。** 未加载 cn-thesis-docx 技能的 Agent 容易破坏原有分节和下划线结构，遗漏快速样式库清理，直接改写目录缓存文本，或用 LibreOffice 估算分页导致续表拆分位置错误。加载 cn-thesis-docx 技能后，Agent 全部写入 Microsoft Word 原生结构，并调用本机 Microsoft Word 完成分页探测、域刷新和 PDF 导出。

<p align="center">
  <img src="assets/eval-workflow.svg" alt="评测流程" width="520" />
</p>

如需查看具体评测步骤或在自己的 Agent 中复测，请参阅 [eval/README.md](eval/README.md)。

## 安装与使用

### 运行前提

- Python 3.9 及以上版本
- macOS 或 Windows 桌面版 Microsoft Word

安装 Python 依赖：

```bash
pip install -r requirements.txt
# Windows 用户需额外安装 pywin32
pip install pywin32
```

### 安装 cn-thesis-docx 技能

直接向所用 Agent 发送下面这句话，由 Agent 自动完成技能安装：

```text
请为我安装 https://github.com/yyyqqqgedfuyeg/cn-thesis-docx 的 skill
```

### 常见对话示例

安装完成后，作者可以直接向 Agent 发送类似下面的请求：

- "把学校发来的 `毕业设计开题报告格式.doc` 整理成干净空白模板，保留封面、页边距和页眉页脚，锁定 Microsoft Word 和 WPS 样式。"
- "检查这篇论文中的跨页表格，把未拆分的跨页表格按文档原有的续表样式拆开并复制表头。"
- "读取文档中导师留下的全部批注，按意见补充对应章节，然后逐条回复批注。"
- "修改第二章标题，刷新目录页码，最后导出 PDF。"

详细操作规则和参数说明见 [SKILL.md](SKILL.md) 和 `references/` 目录。

## 开源协议

cn-thesis-docx 技能采用 [MIT License](LICENSE) 开源。
