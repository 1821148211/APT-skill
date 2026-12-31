# 检查工具

一轮制作中 WPS 只在本线程保留应用连接，每次重新打开并核验目标文档。若报身份不符、写入或关闭结果未知，先对照错误中的路径和输出，避免重复操作。并发时让当前任务完成，其他目录照常备料。分组越界提示 section_overhang 是候选，依据未旋转顶层对象与有同宽题签的矩形框，不能确定跨组意图。查看实图、编辑框和同组对齐关系再决定改法。

在 scripts 下用 python -B -X utf8 run.py 命令名 --help 查参数。新稿先看[实页与回读](native_workflow.md#实页与回读)。局改前后用 compare_layout 对比位置，measure_slide_layout 查对象边界。audit_native_content 查原生内容，recipient_delivery 核交付副本，需要检查 WPS 实际编辑时运行 `python -B -X utf8 run.py wps_edit_probe 已核对.pptx --out 新目录`。只在副本分别抽查文字、表格和已有讲稿。区分漏抽、格式或外框待核与文字读回成功。对照实际画面和原件判断提示。
