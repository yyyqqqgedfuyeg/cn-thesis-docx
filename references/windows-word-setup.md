# Windows 端 Microsoft Word COM 环境检查清单

本技能的 `scripts/docx_cli/core/word_bridge.py` 在 Windows 下通过 `pywin32` 的 `win32com.client.DispatchEx("Word.Application")` 调用本机桌面版 Microsoft Word。在 Windows 机器首次启用前，按以下清单执行冒烟检查：

1. **依赖确认**：
   - 安装桌面版 Microsoft Word，不支持 UWP 或网页版。
   - 安装 `pywin32`：`pip install pywin32`。
2. **`.doc` 转 `.docx`**：底层使用 `FileFormat=16`。
   - 执行：`python scripts/docx_tool.py convert eval/files/毕业设计开题报告格式.doc -o out.docx`
   - 验证：返回 `ok: true`，`out.docx` 可被 `python-docx` 正常打开，任务管理器无残留 `WINWORD.EXE` 进程。
3. **域刷新 `word refresh`**：
   - 执行：`python scripts/docx_tool.py word refresh final_thesis.docx`
   - 验证：目录页码与 `REF` 域文本已刷新，保存成功且全程静默无弹窗阻塞，依赖 `DisplayAlerts = 0`。
4. **PDF 导出 `word export-pdf`**：底层使用 `FileFormat=17`。
   - 执行：`python scripts/docx_tool.py word export-pdf final_thesis.docx -o final_thesis.pdf`
   - 验证：生成的 `.pdf` 体积非零，目录、公式与三线表渲染正常。
5. **交互打开预览 `word open`**：
   - 执行：`python scripts/docx_tool.py word open final_thesis.docx`
   - 验证：桌面弹出 Microsoft Word 窗口展示交付文档。
