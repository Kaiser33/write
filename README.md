# 公文全程写作助手

一个中文 [Agent Skill](https://agentskills.io/specification)，从读材料、辨文种、搭提纲，到起草、逐段改稿、核稿和 Word 排版。既可以直接写出送审稿，也可以陪你一轮只解决一个写作问题。

**[技能入口](skills/gongwen-write/SKILL.md) · [同一组材料写成五种稿件](skills/gongwen-write/references/case.md) · [资料整理说明](docs/sources.md) · [试用场景](tests/scenarios.md)**

## 先看一个例子

> 5月受理200件、退回20件。6月受理250件、退回20件。会上有人建议推广，会议只同意向上级申请延期。帮我把“退件减少两成，会议决定全面推广”改准确。

可改成下文。

> 6月退回20件，与5月持平。退回率由10%降至8%，下降2个百分点。会议同意向上级申请延长试点期限，未决定扩大试点范围。

同一组事实，写报告要交代进展，写请示要明确上级需要批准什么，写纪要则要守住会议实际议定的范围。

## 安装

在支持技能安装的 Codex 中发出这句话。

```text
$skill-installer 请从 https://github.com/Kaiser33/write/tree/main/skills/gongwen-write 安装 gongwen-write。
```

也可以下载仓库，把 [skills/gongwen-write](skills/gongwen-write) 整个目录复制到项目的 `.agents/skills/` 或个人的 `~/.agents/skills/` 下。保留内部目录结构。若同名目录已存在，先核对差异。重新加载技能后，用 `$gongwen-write` 点名调用。其他支持 Agent Skills 的工具可按各自规定导入同一目录。

写作和审稿指引可独立使用。两个 Python 工具按需运行，均在本地处理输入文件。

## 可以直接这样用

| 你手上的材料 | 给助手的请求 |
| --- | --- |
| 几份月报和一份年初计划 | `$gongwen-write 按年初任务对照完成情况，同一事项去重，先给出值得写的三条判断并标出依据。` |
| 年度工作报告 | `$gongwen-write 按立意、结构、标题、段落、句子逐层和我讨论，一次只议一个问题，未确认的建议先别写进稿子。` |
| 一次会议要准备多份稿 | `$gongwen-write 用同一组数字写工作报告和三分钟讲话。报告讲进展和差距，讲话讲取舍。另按议程拟主持串词。` |
| 带批注的送审稿 | `$gongwen-write 只改第三部分，保留已确认的标题。把批注里尚有争议的内容单列，核对改前改后的指标口径。` |
| 有单位格式规范的文稿 | `$gongwen-write 请按配套单位样式生成可编辑 Word，先判标题深度，检查称谓、附件、表格和逐页效果。` |

## 按需查阅

| 写作环节 | 内容 |
| --- | --- |
| [文种与行文](skills/gongwen-write/references/genres.md) | 15 个党政机关公文文种、行文方向、请求与汇报的边界 |
| [取材与核实](skills/gongwen-write/references/evidence.md) | 去重、辨版本、核数据、查引文、处理相互矛盾的材料 |
| [综合材料](skills/gongwen-write/references/work.md) | 总结、述职、工作思路、计划、方案、调研、整改、年度报告 |
| [会议与表达](skills/gongwen-write/references/meeting.md) | 会前议题、报告、讲话、主持、记录、纪要、经验和简报 |
| [谋篇与表达](skills/gongwen-write/references/craft.md) | 立意、选结构、大小标题、段落和引语 |
| [改稿与核稿](skills/gongwen-write/references/review.md) | 限定修改范围、压缩、统稿、检查事实与措辞 |
| [Word 排版](skills/gongwen-write/references/format.md) | 单位常用样式、结构化输入、版面复核和适用限制 |

## 可选工具

在仓库根目录运行，使用 Python 3.9 或更新版本。初校只用标准库。生成 Word 另需安装 `python-docx`。

```sh
python skills/gongwen-write/scripts/lint.py skills/gongwen-write/assets/样稿.md
python -m pip install -r skills/gongwen-write/requirements.txt
python skills/gongwen-write/scripts/to_docx.py skills/gongwen-write/assets/样稿.md 试排.docx
python skills/gongwen-write/scripts/lint.py 试排.docx --json
```

- `lint.py` 支持 UTF-8 文本、Markdown 和 DOCX 正文，定位日期、占位、文种、编号、统计表述等疑点。退出码 0 表示未命中，1 表示需复核，2 表示读取或参数错误。事实真伪、权限和复杂修订仍须人工核实。
- `to_docx.py` 从[标记样稿](skills/gongwen-write/assets/样稿.md)一类的文本新建 Word，不覆盖旧文件。按单位样式处理三级与四级标题切换、称谓、附件、短表和动态页码。该样式与党政机关正式发文格式存在差异，请先核对所用模板。字体由使用者本机提供。
- 自动化测试用 `python -m unittest discover -s tests -v`。另有 [10 个写作场景](tests/scenarios.md)供人工评估模型输出。自动测试不评价文章质量。

## 资料与隐私

仓库只提供原创方法说明、虚构示例、程序与测试。参考书目和取材范围见[资料整理说明](docs/sources.md)。资料中的历史例文和速查表不能替代有效规定。请按本单位要求选用合规环境处理工作稿，避免向公共仓库提交实际材料、批注或个人信息。
