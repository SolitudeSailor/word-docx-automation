# Word 中文排版助手

在 Windows 桌面版 Word 中编辑 DOCX 副本。可以直接告诉 Codex 想要的版式，也可以用 JSON 精确指定哪些段落需要修改。

![虚构报告的封面、目录和正文排版样张](references/print-preview.png)

## 安装

需要 Windows、桌面版 Microsoft Word、PowerShell 7、Git 和 Python 3.13。请先确认 `python --version`。默认中文样式使用宋体和黑体，英文使用 Times New Roman。

在 PowerShell 中执行以下命令。已有同名技能时，请先备份，或改用其他空目录测试。

~~~powershell
git clone https://github.com/SolitudeSailor/word-docx-automation.git "$HOME/.codex/skills/word-docx-automation"
Set-Location "$HOME/.codex/skills/word-docx-automation"
pwsh -File ./setup.ps1
~~~

安装脚本在技能目录内创建 Python 环境，下载依赖并运行测试。彩色鼠标是可选项，见[光标模块接入说明](THIRD_PARTY.md)。未安装光标模块时，Word 仍会正常编辑。

## 用一句话开始

在 Codex 中选择 `word-docx-automation` 并提供文件。例如：

> 帮我排版这份报告，保留学校封面和评分栏，统一标题、正文和图注。不要修改数据、公式和代码，另存为新文件。

用户模板优先。默认版式及处理步骤见 [SKILL.md](SKILL.md)。新建报告支持封面、分节页码、自动目录和可编辑三线表。修改现有文档时，先识别文档结构，再决定哪些内容适合批量调整。

## 在本地验证

在仓库根目录运行。请使用空闲的输出文件名，已有文件不会被覆盖。

~~~powershell
$py = './scripts/_word_env/Scripts/python.exe'
& $py scripts/bootstrap_cn_doc.py demo.docx
& $py scripts/word_modes.py demo.docx result.docx --plan examples/demo.json --pdf --close
~~~

第一步生成虚构样稿，第二步调整标题、设置重复表头，生成 Word 和 PDF。`--close` 关闭本次专用 Word 实例，去掉后可留在 Word 中查看。示例只需几步，可能在光标出现之前就已完成。

| 参数 | 用途 |
| --- | --- |
| `--plan 文件.json` | 按唯一段落全文匹配。支持字体、字号、缩进、段距等部分格式，以及表头重复和内嵌图片居中。见[示例](examples/demo.json)和[参数说明](references/word-modes.md)。 |
| `--lab` | 识别首表含实验正文和成绩评定栏、具有特定八节标题的学校模板。仅处理匹配内容，其他模板请单独制定方案。 |
| `--pdf` | 在 DOCX 旁导出同名 PDF。 |

`--lab` 和 `--plan` 二选一。两者均不提供时，仅执行另存、常用域更新和校验。命令行脚本本身不调用大模型。

## 验收与限制

- 只处理可信 DOCX。检测到文档保护、开启修订或存在未处理修订时停止。不要在运行中手动修改工作副本。
- 保存前后对比主文档非域文字及部分对象数量。对复杂公式、浮动图片、页眉页脚和分页仍需检查。可用 `& $py scripts/inspect_docx.py result.docx` 辅助检查。
- `edit_seconds` 仅统计格式编辑阶段。`elapsed_s` 是从脚本启动到各阶段的累计秒数，不含外部工具调度。光标只取最新位置，不排队回放。
- 运行测试用 `& $py -m unittest discover -s tests -v`。单元测试无需打开 Word。上面的本地验证会启动 Word。

仓库仅包含技能、参考资料和虚构示例。依赖环境、用户文件、光标源码和生成物均排除在版本控制之外。
