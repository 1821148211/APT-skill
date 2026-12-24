# 现成组合

普通制作可用 d.compose(页眉,总述,来源,content,points=数据,notes=讲稿,base=素材目录) 快速生成一页，后三项按需传。content 是下列某一种组合的字典。图片可写路径，或用 {"image":"局部.png","original":"全图.png","panel":"图 3 左侧"}。共同条件用 condition，跨组结论灰条用 summary，局部无底结论用 d.page 的 p.finding。组合参数仅约束本接口。需要不同比例或多个图表时用 [d.page](native_workflow.md) 自主安排。

compose 是可嵌套的局部读序。cols 从左到右，rows 从上到下，按需要分区。可用 weights 给相对份额，默认等分。按原图长宽与文字行数分配，宽窄不同也要让同一层对齐。局部可用
- image 给图或裁图对象，按需加 title 分题、finding 蓝色发现、note 就地解释、highlight 重点短语数组。仅图也可。highlight 对应 note 中的原词。
- facts 给 2–4 对 [短对象,单行说明]，notes 给 2–4 对 [小标题,解释] 编号分隔，process 给 2–4 对 [操作,产物] 原生箭头。必要时让同一过程跨越下方多组证据。
- bars 给量名及单位，数据仍用本页 points，可设 digits。该接口每页一份柱图数据。留足约三分之二页高。
- 跨图同尺度比较也可用下方 sequence 加 shared_axes 为 true，拆成 2–3 幅同域图。

例如上半幅交代整体方法，下面左右各自读出证据。也可将一侧换成纵向两组、另一侧保留大图，或让外层三步各带自己的发现。按问题决定，不固定页型。
```json
{"compose":{"rows":[{"cols":[{"image":"装置.png"},{"facts":[["标定","用标准样品确定零点"],["测量","扣除同批空白读数"]]}],"weights":[4,5]},{"cols":[{"title":"标定曲线","image":"标定.png"},{"title":"留出样品的偏差","image":"验证.png"}]}],"weights":[4,5]}}
```

### 简式

- targets 为两至三项 [小标题,解释,[u,v],重点短语]，另给 image。最后一项强调可省。指向可见对象边缘，按上下顺序。
- readings 为两个 {"label":"组名","value":"原值"}，另给 image、caption、metric、notes（1–2 个 [加粗前缀,后续文字]）。
- stages 为 2–4 个 [操作,产生的中间量]，另给 image 表达过程，或 handoff 概括传递对象。
- groups 为两至三项 [题名,图,说明,可省的重点短语]。独立判断各自成框。两组共用判据另给 common，转为总框与浅色分题。
- measurements 为 2–3 项 [对象,工况,图,量名,读数]，双指标的量名与读数各给同序二元数组。同量同序的两张窄图自动左右配对，宽图逐行对读。
- comparison 为 2–3 个 {"condition":"组别","detail":"说明","value":"数值"}，或均用 {"term":"名词","detail":"说明"}。另给 condition。数值可给 emphasis 重点行号，从 1 起算。
- chart 取 bars，完整数据使用 points 的 [系列,类别,数值]。另给 condition 写量名与单位。可给 digits、单系列 reference 与 emphasis 类别列表。连续数据用 sequence 取 trend 或 scatter，另给 series、axes，series 按系列名给出 [[x,y],…]，axes 按横纵顺序给出两个 [轴名含单位,下限,上限,步长]。
- matrix 为含列头和行名的矩形字符串数组，emphasis 可列出从 1 起算的重点格 [行,列]。
- figure 仅给一张可独立读懂的通栏原图，另给 caption，必要时用 interpretation 写一条线型或趋势解释。

例如某项的 content 可写为
```json
{"condition":"同一批测试样本，误差越小越好","comparison":[{"condition":"基线","detail":"沿用初始参数","value":"8%"},{"condition":"校准后","detail":"仅修正传感器偏移","value":"5%"}],"emphasis":2}
```
示例数字仅示意。
