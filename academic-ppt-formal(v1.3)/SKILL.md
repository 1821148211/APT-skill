---
name: academic-ppt-formal
metadata:
  version: "1.3.0"
description: 用学术 PPT 丰富版制作、重新优化或审查可编辑的科研演示稿。适用于文献精读、组会、实验进展、开题、中期、答辩、会议和授课，支持自带模板、旧稿重排和单页。指定本 Skill 的出稿任务从 run.py flow 开始，交付核实执行记录和实际文件。仅写文章、检索或列参考文献不制作幻灯片。
---

# 学术汇报 PPT · 丰富版

用能回到原件的证据，帮听众做出一个具体判断。用户指定本 Skill 时，优先按本次明确要求使用这一份副本。下文 `run.py` 指 `python -B -X utf8 "<本目录>/scripts/run.py"`。在独立工作目录操作，保留原件、认可过的手调和历史版本。用户只需提供普通指令和材料，下面的文件与操作由制作者完成。

## 先分清交付范围

- **制作或重新优化**。新稿、重排、改版、整稿美化、内容不变的重新设计、指定若干页或仅一页，都按下面完整制作。用户给了 PPTX、要求沿用母版、问题看似简单，均不构成局改授权。不得只读说明、仅改 XML、直接另存原稿、另用其他流程再补写执行凭证。
- **明确限定的小修**。仅在原话把改动限定到具体对象，如“只改第 3 页图注里的单位”，按[限改](references/workflow.md#限定范围修改)执行，保护其他对象。指定页面重做仍要做证据和版式设计。授权不足时不扩大修改。
- **只审查、只要提纲或讲稿、只问用法**。按要求答复或交文字，不生成多余文件，不声称完成演示稿制作。有明确限制或技术阻碍时保留已做部分，指出失败步骤、实际原因和可行恢复路径。不能擅换用户指定模板或降级。

## 一条制作路径

先读用户原话和允许使用的材料。选主场景 `paper` 单篇、`review` 综述、`progress` 进展、`proposal` 开题、`midterm` 中期、`defense` 答辩或结题、`conference` 会议、`course` 学生、`teach` 教师、`case` 定性。模板选择与汇报场景分别判断。

```text
run.py flow begin 工作记录 --request-file 需求.txt --scene paper --source 论文.pdf --script
run.py flow plan 工作记录 talk.story.json --task talk.task.json
run.py flow build 工作记录 make.py talk.pptx --wps 实页
run.py flow deliver 工作记录 汇报题名
run.py flow verify 工作记录 --pptx 汇报题名/汇报题名.pptx --pdf 汇报题名/汇报题名.pdf --script 汇报题名/逐页讲稿.md --expect full
```

示例按通用版和逐页讲稿编写。不交讲稿时去掉首尾两条命令中的 --script 及其文件参数。配套蓝色完整单篇在 begin 同时写 --scene paper 和 --mode paper，前者选内容指南，后者启用固定文献导读。通用版不会自动生成该页。

这五行对应不同阶段，按实际对象换名，不能一次空跑。也可用 `--request "完整原话"`。有逐页讲稿要求用 `--script`，多份原件重复 `--source`。优化已有稿在 **begin** 加 `--base 原稿.pptx`，指定模板加 `--template 原件.pptx` 或 POTX。两者自动走 custom。没有指定模板或受保护基线用 portable。项目明确指定并核实配套原件时，按[受保护路径](references/templates.md#找到正确的原件)选 `--mode sample`、`research` 或 `paper`。缺指定资产时说明缺项。

1. **内容与证据**。begin 实际检查环境、模板并生成指南。按提示从 index.json 分阶段读对应文件，已读未变的不重读。先核原文主张的条件、最强对手、负结果和反例。给新生说明方法为什么有效、代价是什么。单篇打开原图和补充材料，核时点、样本、单位与图注。分开作者原报、观测、复算、推断和建议。无材料只做明确的教学模拟。先写[证据提纲](references/fieldwork.md#从原件到一份提纲)，有时限、页数、讲稿等约定时写[任务文件](references/tools.md#任务复核)，无约定省略 --task。
2. **逐页设计**。plan 读取真实提纲并运行设计工具。按研究关系选原图、局部放大、同序读数、可编辑图表或流程，核实箭头的含义。最难的对照先试排，检查下一处读法切换。相同条件对齐，不按部件数量评好坏。记录具体读序、证据对象和参照。
3. **原生制作**。用 `run.py design --api 名称` 查签名。通用和配套模板用 [Deck](references/native_workflow.md)，自带模板和旧稿用 [open_template、Page.on_template 和 save_template](references/templates.md#在模板正文页使用同一套部件)。只运行自己为本次编写并检查过的脚本。通过 build 实际制稿，绑定原件、部件及输出。缺 WPS 时先去掉 `--wps 实页`，按[外部实排](references/workflow.md#复核与返工)继续。
4. **复核和交付**。退出 3 表示待人工核对。先按 reader 的任务独立初读或如实自检，再查原文、所有实页、连翻、讲稿、编辑行为和反证，填写[实页记录](references/tools.md#四遍独立复看)。实质问题回上游修正。deliver 结案并另存到新目录，verify 对照最终文件。只给用户需要的成品，另说明评审范围和未验项。对外发送另按[收件副本](references/recipient-delivery.md)和用户授权。

## 如实报告

`run.py flow status 工作记录` 查下一步。[执行凭证](references/workflow.md#怎样报告进度)可回查本次运行及实件。只看 SKILL.md 就说“已读说明”。已生成但未完成核对时说明具体阶段，不能宣称通过。只有当前成品的 `flow verify` 返回 VERIFIED 才能报告完整路径验收，SCOPED_VERIFIED 只适用于指定改处。科学结论、真人试讲和真实编辑能力按实际证据分别说清。
