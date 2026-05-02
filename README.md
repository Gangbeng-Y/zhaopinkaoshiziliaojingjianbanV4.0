# 招聘考试资料 V4.0

这是一个干净的最小可运行 starter。日常使用方式：

1. 把真题截图放入 `input_images/`。
2. 在 Codex 中输入 `处理图片`。
3. Codex 按固定提示词生成两份 Markdown 草稿。
4. 运行 `python scripts/render_docx.py` 生成两份 Word。

V4.0 只输出：

- 真题试卷解析版。
- 时事热点押题资料。

V4.0 不生成校情校史 Word，不做质检，不写复核清单，不生成报告。

## 辅助命令

```powershell
python scripts/prepare_batch.py
python scripts/render_docx.py
```

`prepare_batch.py` 会创建 `batch_work/<批次>/manifest.json` 和草稿目录。内容草稿由 Codex 批处理生成，脚本只负责确定性辅助。
