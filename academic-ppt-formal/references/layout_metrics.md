# 定量起排与复测

用 run.py measure_slide_layout 文件.pptx --slide 3 读实际边界，换成目标页号。原生封面、导读、页脚和已认可手调按原位置。新排版心、条高、字体与内边距看[层级表](authoring.md)。

proof 在现有渲染上写 render-review.json。按 slide 实体页码及 id 找到对象。frame 是原生框，ink 是 PDF 字符附近同色像素的外包估计，均为页内 pt 的左、上、右、下。lines 给出实排断行线索。比较上下净距用下组上沿减上组下沿，横向用右组左沿减左组右沿。同一位置分别量框和字。先消除框冲突以保证编辑空间，再调整画面中真正看见的距离。用 top 对齐的行改了行数时，同组图注和分隔线一起复看。

report.render_watch 标出短尾、单位断开、可能越界、分散短句等候选。普通图注若离别组更近，优先贴回原图。若几处指向同一事实，只在最容易读到的位置留一次。改稿后按同宽 PNG 复看。未匹配 ID、旋转、组合、原图和图表内部要直接看图。相同颜色、重叠、特殊符号和 PDF 字序会影响估计。提示只帮助定位，不能据此认定遮挡或自动删字。

说明列略高时，若几句合讲同一件事，可用 [studio.explain](native_workflow.md#从解释到构图) 的 compact=True 共用一个可编辑正文框，句间换行，返回单元素列表。facts 和 links 用整段或分别引用完整单句，不能用段内若干句拼成的片段。独立列表、加粗开头或需要分别定位的说明保留分框。配套页眉线下约 11 pt 起排总述，标题条到直属正文框从 5.35 pt 净距起看。对照组先对齐同级图、标题和读数，再按实际字高调整组内外间隔。自动分隔线按两组对象框的间隙居中，复看两侧可见净距。用 run.py measure_row_centers --help 和 run.py measure_pdf_edges --help 查实测参数。

## 算式与参照

在 native 绘制函数中调用 `research_layout.calculation_row(p, (x,y,w,h), terms, operators)`。terms 传 2–4 对题签和数值文本，operators 每个间隔一个符号。区域高至少 84 pt。用 render-review.json 的 operator_row 和实际画面检查运算符与数字的对齐。复杂分式另排。
