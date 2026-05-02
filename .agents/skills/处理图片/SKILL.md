---
name: 处理图片
description: V4.0 最小批处理流程。用户说“处理图片”时，扫描 input_images，按固定提示词生成真题解析版和时事热点押题资料两份 Word，不做质检、不做复核、不生成报告。
---

# 处理图片

## 触发

用户输入以下任一表达时使用本 skill：

- `处理图片`
- `继续处理图片`
- `处理 input_images`

## 先读

每次开始先读取当前 V4.0 工作区内：

- `AGENTS.md`
- `基础资料/prompts/exam_analysis_prompt.md`
- `基础资料/prompts/hot_topics_prompt.md`
- `基础资料/templates/README.md`

不要读取旧项目的 `AGENTS.md`、旧 `codex_work`、旧报告、旧复核清单、旧 Word 或旧 API key。

## 工作流

1. 运行 `python scripts/prepare_batch.py` 扫描 `input_images/`。
2. 在对话中汇报批次 ID、图片数和草稿目录。
3. 1 张图片由当前线程处理；2 张及以上按不重叠图片任务启用并行 Codex 子代理。
4. 每张图片只做必要内容提取：学校名、年份、岗位、题型、分值、可见题干或题点。岗位默认固定为“辅导员”。
5. 对每个任务目录写两份 Markdown 草稿：
   - `exam_analysis.md`
   - `hot_topics.md`
6. 写草稿时必须投喂对应固定提示词和 V4.0 追加格式要求；模板只做结构、答案密度和节奏参考。
7. 运行 `python scripts/render_docx.py`，只渲染两份 Word。
8. 完成时汇报输出目录和 Word 文件路径。

## 不做的事

- 不生成校情校史 Word。
- 不生成校情校史 Markdown 草稿。
- 不运行质检脚本。
- 不写复核清单。
- 不写批次报告。
- 不展示制作过程、来源说明、URL、模板广告、联系方式或 AI 自述。
