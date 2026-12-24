# 模板与已有稿

## 模板流程

用户指定原件或手调稿时从副本开始。保留校徽、页眉、母版、版式和用户未要求改的对象。指定原件缺失就说明，先做不依赖它的工作。已有稿局改用原生对象精准替换，只改授权范围。复杂组合或宏文件确认能无损保存后再改。

### 找到正确的原件

若明确指定本地 bit-research-slide-library.pptx 且配套基准齐全，用 Talk(library=原件路径) 或 Talk(中文题名, paper=资料, library=原件路径)。仅支持已核对指纹的原生库，先校验配套页，再写入库副本并比对正文版式链。其他版本或模板走下方自带模板流程。不要改写 Talk 的 p、layout 或 original，也不要绕过保存入口。模板不匹配时核对路径和入口。

普通 Talk() 会在配套基准齐备时使用原件，否则用内置去标识母版。指定配套版用 portable=False，指定无标识用 portable=True。配套原件在本地，按校验指纹读取。可设置 ACADEMIC_PPT_FORMAL_ASSETS 指向已有模板根目录，保留校验基准子目录。用 run.py doctor --mode paper 检查单篇配套原件，匿名版用 --mode portable。没有原件也能完整制作匿名稿。

## 配套蓝色单篇固定导读

整篇文献汇报用 Talk(中文题名, paper=dict(title=原题,author=作者,journal=出处,image=图片路径,summary=一句研究概括))。按需加 cover_notes、opening_notes，配套版另有 closing_notes。配套与通用版均在第 2 页生成原生导读。配套整稿另含致谢。封面署名日期用真实信息，缺失留空并告知待填。节选只做所需页。

左栏用实际刊期封面，无法核实则用所讲版本的论文首页。右栏题名、作者、出处配渐变签和原生标记，下方灰条概括研究。原生对象与精确尺寸见 [样式参数](rich_style_profile.json)。题名变长时用 WPS 实测顺排各栏，检查末栏与灰条，保留准确题名。

## 模板与正文分工

先看一张真实正文页，用 run.py measure_slide_layout 模板.pptx --slide 3 --template 查看实际位置和色值，换成真实页码。避开上下栏及侧栏，按可用宽高分配空间。按标题、填充、重点和线条的实际用途取色，主色缺浅色搭配时可混约九成白。科研图颜色随原义。

### 自带模板正文实施

~~~python
from template_guard import open_template, save_template, template_differences
from studio import TemplatePage
deck = open_template(original)  # pptx 或非宏 potx
slide = deck.slides[n-1]
p = TemplatePage.attach(slide, primary, source, lead=lead,
                        heading_box=heading_box, source_box=source_box)
# 新内容使用 p.text、p.picture 等，原生标题占位符沿原件修改
save_template(deck, output, {str(n):p.plan})
print(list(template_differences(original,output,{n:n})))
~~~

primary 传实际主色 HEX。框用 (x,y,w)，需要灰条加 summary_box，可传 pale 和 tones。页映射用成稿实体页号对应原件页号。模板对比只覆盖映射页的版式链，逐页另查固定元素和改动范围。局改不批量回写其他文本框。
