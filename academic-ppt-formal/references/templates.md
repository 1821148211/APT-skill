# 模板与已有稿

## 模板流程

从指定原件或手调稿副本开始，保留校徽、页眉、母版和版式。原件缺失时说明，先做不依赖它的工作。局改只替换授权范围内的原生对象。复杂组合或宏文件确认能无损保存后再改。

### 找到正确的原件

[produce](research.md#正文设计) 默认查找同级 `engineering-academic-ppt-style/assets/bit-research-slide-library.pptx`，找到即传给 Talk。直接调用 Talk 用该库时传 `library=原件路径`。先校验配套页，保存时核库指纹、写入库副本并比对正文版式链。不要改写 Talk 的 p、layout 或 original，也不要绕过保存入口。其他版本或模板按[自带模板流程](#模板与正文分工)处理。

`library` 要求配套齐全。未传库时，Talk 默认用配套原件，缺失才自动用去标识母版。指定配套版用 `portable=False`，校验失败时核对路径与入口，不擅换模板。`portable=True` 跳过自动选库，不能与 `library` 混用，只去模板标识，不清除作者、题录和文件属性中的身份信息。

按[环境与依赖](fieldwork.md)检查。可设 `ACADEMIC_PPT_FORMAL_ASSETS` 指向已有模板根目录，保留校验基准子目录。用 `run.py doctor --mode paper` 检查单篇配套基准。

## 配套蓝色单篇固定导读

整篇文献汇报用 research.produce 传 title=中文题名 和 paper=dict(title=原题,author=作者,journal=出处,image=图片路径,summary=一句研究概括)。直接使用底层接口时对应 Talk(中文题名, paper=资料)。配套与通用版均在第 2 页生成原生导读。配套整稿另含致谢。封面汇报人、单位、日期用真实信息，缺失留空并告知待填。节选只做所需页。

作者按出版顺序，可用逗号等分隔符同行排，长名单可在完整姓名之间换行，不断开单个人名、不加空行。若实排仍放不下，按引用规范简写。会议出处用“会议论文 名称 年份”，未载写已核实类型或“未注明”，不拿机构充当出处。灰条概括这项工作的主要发现。涉及比较时写清比较对象。

正式发表的期刊论文主动查期刊官网对应卷期，核实后用 image 传当期封面。无法核实时明确传正式版首页。预印本用所讲版本首页，produce 可直接取提纲旁的 `material/p01.png`。研究插图留给正文。

右栏题名、作者、出处配渐变签和原生标记，原生对象与尺寸见[样式参数](rich_style_profile.json)。配套版用 WPS 按自然字高顺排各栏，保留准确题名、字号、题签和灰条，复看末栏与灰条的间距。

## 模板与正文分工

自带模板先看正文实页，用 `run.py measure_slide_layout 模板.pptx --slide 3 --template` 量位置和色值，换成实际页码。避开上下栏及侧栏，按标题、填充、重点和线条的用途取色。缺浅色时主色可混约九成白。科研图颜色随原义。

### 自带模板正文实施

从 template_guard 导入 open_template、save_template、template_differences，从 studio 导入 TemplatePage。用 open_template(original) 读取 pptx 或非宏 potx。用 TemplatePage.attach(slide, primary, source, lead=总述, heading_box=总述框, source_box=页注框) 接入原页，沿用原生标题占位符。save_template(deck, output, {str(实体页码):页面.plan}) 另存。

primary 传实际主色 HEX。文字框用 (x,y,w)，需要灰条加 summary_box，可传 pale 和 tones。正文按实际可用区给出矩形，不用 p.area()。用 `template_differences(original, output, page_map)` 逐项查看差异，成稿实体页号映射到原件页号。模板对比只覆盖映射页的版式链，逐页另查固定元素和改动范围。局改不批量回写其他文本框。
