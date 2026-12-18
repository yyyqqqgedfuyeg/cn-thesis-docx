# cn-thesis-docx 技能评测指南

本目录存放评测题库、输入样例、触发率测试集和自动校验脚本。单次评测产生的 `eval/data/`、`eval/index.html` 和 `eval/deliverables/` 体积较大，已在 `.gitignore` 中忽略，不随仓库提交。

本目录中的日志解析脚本 `eval/utils/parse_antigravity_log.py` 和 `eval/utils/antigravity_logs/` 仅适用于 Antigravity，因为它们直接读取 Antigravity 本地会话目录中的日志。如果你使用其他 Agent 自行评测，可以直接向 Agent 发送下面这句指令：

```text
请整理并导出本轮任务的完整执行流程、工具调用记录和耗时摘要，然后核验最终生成的 .docx 文档结构。
```

拿到记录后，再运行 `eval/utils/verify_docx_batch*.py` 校验产物 XML 和排版指标即可。

![评测流程](../assets/eval-workflow.svg)

## Antigravity 评测步骤

1. **定义评测题目。** 在 `eval/evals.json` 中维护提示词、相对路径输入文件和客观验收标准，并把输入文件放入 `eval/files/`。
2. **并行对照执行。** 同轮派发两个独立子 Agent 完成同一道题目。实验组加载 cn-thesis-docx 技能并把结果写入 `eval/data/caseXX/with-skill/outputs/`。对照组完全隔离技能目录且不读取脚本源码，把结果写入 `eval/data/caseXX/no-skill/outputs/`。
3. **提取日志和指标。** 运行 `eval/utils/parse_antigravity_log.py extract` 从 Antigravity 会话日志提取 `timing.json` 和 `metrics.json`，再经 `eval/utils/antigravity_logs/cleaner.py` 清洗对话记录。
4. **自动校验产物。** 运行 `eval/utils/verify_docx_batch*.py` 核验产物 XML 和排版指标，生成 `grading.json`。
5. **汇总基准并人工评审。** 运行 `python3 eval/utils/eval_viewer/server.py ./eval --port 3117` 启动本地评审台，对照图表和文档预览记录修改意见。
6. **修复并复测。** 根据评审意见修改 cn-thesis-docx 技能代码和文档，再重新执行测试。

## 文件用途

- `evals.json` 存放全部评测题目、输入文件清单和客观验收标准。
- `files/` 存放评测使用的 `.doc` 和 `.docx` 学校模板以及测试图片。
- `trigger-eval/eval_set.json` 存放 20 条正反触发率测试集。
- `utils/` 存放 Antigravity 日志解析、只读校验、归档和评审台脚本。
