# 现成组合

沿用 studio.Talk 时，d.compose(页眉,总述,来源,content,points=数据,notes=讲稿,base=素材目录) 接受下列一种字典。可选 condition 共同条件、summary 跨组判断。图片给路径或含 image、original、panel 的字典。以下参数仅适用本接口。自由构图见 [d.page](native_workflow.md)，整稿见 [research](research.md)。

## 嵌套组合

compose 用 cols 横排、rows 纵排，weights 按图幅与行数分配，默认等分。子区可给 image，按需附 title、finding、note、highlight 原词列表。facts、notes、process 分别给 2–4 对对象与说明、编号题与解释、操作与产物。bars 给量名及单位，读本页 points，digits 控制精度。

## 简式

- targets 配 image，给 2–3 项 [标题,解释,[u,v],可选强调]。readings 配 image、caption、metric、1–2 对 notes，给两个含 label 和 value 的读数。
- stages 给 2–4 对操作与中间量，配 image 或 handoff。groups 给 2–3 项 [题名,图,说明,可选强调]，两组共用判据用 common。
- measurements 给 2–3 项 [对象,工况,图,量名,读数]，双指标同序。comparison 给 2–3 个含 condition、detail、value 或含 term、detail 的字典，另给 condition。
- chart 取 bars，points 每项 [系列,类别,数值]，condition 写量名与单位，可给单系列 reference。sequence 取 trend 或 scatter，series 按系列名给坐标对，axes 按横纵轴给 [轴名含单位,下限,上限,步长]。shared_axes 可拆成 2–3 幅同域图。
- matrix 含列头和行名。emphasis 对比较项、柱图、矩阵分别给行号、类别列表、[行,列] 列表，序号从 1 起。
- figure 给通栏图，附 caption 和可选 interpretation。
