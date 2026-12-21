# 学术 PPT · 丰富版

**V1.4.0**　适用于能读取本地文件并运行 Python 的 AI 助手。

把论文、实验记录或旧稿整理成可编辑的学术演示稿。适合论文精读、组会进展、开题和答辩。可以沿用自己的母版，也可以从通用版开始。按需交付同版 PDF 和逐页讲稿。

## 第一次使用

单独解压，告诉助手使用本目录的 SKILL.md，再把材料交给助手，说明听众、时长和需要交付的文件。例如：

> 用丰富版把这篇论文做成 8 页中文组会 PPT，含封面，讲给刚入组的研究生听，时长 10 分钟。请保留原图图例，区分论文结论和你的推断，交付可编辑 PPTX、同版 PDF 和逐页讲稿。

> 用丰富版优化这份开题报告，保留原母版和页眉。请用附表核对关键数据，另存新稿，保留原文件。

## 安装到 Codex 与升级

可先在技能目录外解压试用，明确指定 [SKILL.md](SKILL.md) 路径。正式安装时，将包含 SKILL.md 的 academic-ppt-formal 文件夹放到 ~/.codex/skills/ 下。升级前将旧版完整备份到技能目录外，避免同名技能并存或覆盖混装。检查项目中指向旧路径的设置，重启 Codex 并在新会话确认版本 1.4.0。保留旧工作记录，新任务重新 begin。卸载时移出本版目录，需要回退时恢复备份和原路径。

## Python 环境

需要 Python 3.10 或以上。推荐在独立虚拟环境中安装。以下命令从本目录运行，虚拟环境放在用户主目录，已有同名环境时请换一个新名字。若已有合适环境，可直接用对应解释器运行最后一行自检。

**Windows PowerShell**

```powershell
$envDir = Join-Path $HOME 'academic-ppt-env'
python -m venv $envDir
$py = Join-Path $envDir 'Scripts/python.exe'
& $py -m pip install --only-binary=:all: -r ./requirements.txt
& $py -B -X utf8 ./scripts/run.py doctor
```

**macOS 或 Linux 的参考命令，尚未完成实机验收**

```sh
python3 -m venv "$HOME/academic-ppt-env"
py="$HOME/academic-ppt-env/bin/python"
"$py" -m pip install --only-binary=:all: -r ./requirements.txt
"$py" -B -X utf8 ./scripts/run.py doctor
```

检查输出中的 `missing` 是否为空，并确认 `skill` 和 `executable` 指向本目录和预期解释器。若使用新虚拟环境，请让助手用该解释器运行技能。自检只检查环境，不代表演示稿已通过验收。

### 模板和实排

- 通用模式无需学校模板。若需套用自己的模板，请提供有权使用的 PPTX 或 POTX。本项目不附带学校模板、校徽、字体或办公软件。
- Windows 下使用 WPS 后台实排，需安装并能正常启动 WPS 演示，在上面的 PowerShell 会话中执行 `& $py -m pip install pywin32`。这是可选依赖。
- 无 WPS 后台时，可通过目标演示软件导出同版 PDF。部分原生稿还需要同版文本框测量结果。见[外部实排说明](references/workflow.md)。跨设备请复查字体、换行及图表位置。
- 文字和原生图表可以编辑。论文插图保留为图片时，图内曲线无法直接逐点修改。科学结论仍需对照原件判断。

## 文件与数据

| 入口 | 用途 |
| --- | --- |
| [SKILL.md](SKILL.md) | 助手读取的技能说明 |
| [agents/openai.yaml](agents/openai.yaml) | 显示名和调用提示 |
| [scripts/run.py](scripts/run.py) | 依赖自检、指南和制作流程 |
| [references/composition.md](references/composition.md) | 主证据选图、分组、差值和实页复核 |
| [references/workflow.md](references/workflow.md) | 分阶段操作、异常恢复和验收说明 |
| [references/proof_sheet.md](references/proof_sheet.md) | 可选的本地实页与讲稿对读 |
| [requirements.txt](requirements.txt) | 五项直接依赖，未固定具体版本 |
| [release_files.json](release_files.json) | 运行包的文件清单，含使用说明和依赖清单 |

工作记录可能包含本地路径和需求原文，对读网页可能含原件和备注。分享前请核对演示稿、隐藏页、备注和嵌入工作簿。不要把工作记录或对读网页直接作为公开成果。使用在线助手时，请按所用平台的数据处理方式决定可提供哪些材料。

## 许可

技能使用 [MIT 许可](LICENSE.md)。第三方依赖适用各自许可，参见 [PyMuPDF 的许可说明](https://pymupdf.readthedocs.io/en/latest/about.html)。请自行确认研究资料、图片、字体及标识的使用授权。
