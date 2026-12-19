# 制作时登记对象合同

## 角色合同

新稿 v2 可见 body 在页级写 [structure](layout_choices.md#外框和标记各管什么)，由 Deck.body 生成。检查实际页眉、图表和解释的分布、框与实底题签和组内成员。不可从几何可靠推断的归属仍须看实页。locate 由 point_to 登记 targets，逐项关联行号、标题、图、引线、图内比例和位置说明。检查线两端与对象相对位置。普通新稿同排框或同列框边缘、编号列和标题起点用 1 pt 几何容差，编号列下方单项正文与标题左缘用 2 pt。同列独立短项允许整组用原生 Ø。新制原生稿的水平组间线与紧接的实底数字号间净距不足 4.5 pt 时重排，其他低于 7.2 pt 的登记间距提示核查。正文主体范围不足可用宽或高约 64%、一端留空超过可用高约 26% 时提示复核。它们是检测用的近似值，不能推断原图白边、光学居中和内容质量。历史缺字段可定位问题，不构成新稿通过。

通用原生新稿、蓝色受保护新稿与适用的对象级局改在[落对象](authoring.md#起稿与套版)时登记，保存后直接用于[严格文件检查](tools.md#严格文件检查)。按对象查[文本](#文本与段落)、[题签与图框](#题签图片与边界)、[线与箭头](#线箭头与分隔)或[原生数据](#图表与表格)。

```powershell
python -B -X utf8 scripts/measure_slide_layout.py "工作稿.pptx" --inventory
```

清单给实体页、形状 ID、名称、框与模板指纹。用 `--slide 2` 聚焦一页，附 `--pair 4 8` 比两个无旋转顶层框。

| 范围 | 登记 |
| --- | --- |
| 通用 | `schema_version: 2`、`mode`、实际 `slide_count`、以一基页码字符串为键的 `slides`，每页 `objects` 用唯一 `shape_id` 或 `name`。 |
| 通用原生稿 | 构造器自动写 `template.family: portable` 和 `scenario: other`。整稿封面含标题和已给的署名信息，其余均为正文。正文有独立页眉与 `header_rule` 页首线。核通用几何与本稿母版，不能用这一路替代受保护校版。 |
| 蓝色新稿／试排 | `full` 或 `sample`，按实体页登记含隐藏页。用 `cover`、`body`、`section`、`paper_opening`、`closing` 辨认页型。仅固定页眉的章节分隔用 `section`，空白样稿用 `sample` 的 `starter`。单篇 `scenario: single_paper`，第 2 页走[固定导读](templates.md#配套蓝色单篇固定导读)，其余按 `research` 或 `other`。蓝色原生致谢登记 `closing` 和 `objects: []`，与可信原模板最后一页比对。 |
| 模板与证据 | `template.layouts` 和 `template.masters` 登记获准模板的部件 SHA-256，固定结构另以独立原件核对。完整稿正文用 `claims` 登记 `claim_id`、非空 `evidence_ids`、`source`，判断和证据均指本页已登记对象 ID，有无实证判断按[正文用途](#正文用途与证据回读)区分。获准隐藏且不支撑主线的备页登记 `backup_purpose`。 |
| 局改 | `mode: revision`、`baseline_sha256`，逐对象列获准变化。 `removed_shape_ids` 登记删除项。要改图表、工作簿、图片、备注或关系时，顶层 `related_parts` 记录部件与新 SHA-256（删除填 `null`），核所有共享页的授权。换模板、改页数或页序走[页映射](structural-revision.md#结构性改稿)。 |

### 正文用途与证据回读

蓝色第 2 版新制合同的主线正文，在页级写 `page_purpose`。有结果、贡献、机制或比较判断用 `finding`，即使页眉写研究方法。纯背景或条件用 `context`，纯操作用 `method`，拟开展工作用 `plan`。完整稿每张正文均保留 `claims`。后三类无实证判断时可用空数组。固定页、局改和登记了 `backup_purpose` 的隐藏备页不加该字段。旧合同可沿用，未标用途且无判断的主线正文会提示人工核实。

例如在已有正文页对象清单同级加入以下两个字段，ID 换成本页实际数值。

```json
{
  "page_purpose": "finding",
  "claims": [{"claim_id": 3, "evidence_ids": [5, 8], "source": "Fig. 2c–d"}]
}
```

同一判断下证据 ID 去重。用写有判断的对象指向支持它的图、表、读数或实质说明。登记用途后，结果页无判断、页注冒充判断、仅以图题等导航文字或连接箭头举证会被拦截。定位箭头指向图中某处时，证据登记图本身。原合同中已禁止的证据角色仍禁用。

严格检查的 `evidence_review` 按实体页列实际总述、收束、判断原文、对应对象及所报出处。图片、表格、图表可能只有 ID 和角色。照着 ID 看实页及原文，核对分图、量名、基准、条件和不等号。首尾完全同文会提示复核。工具无法判定用途填得是否恰当、图片内容是否支持结论或出处是否真实。

### 局部授权与例外

`allowed_changes` 省略或 `[]` 为仅复核。改字用 `text`，保留段落及 run 结构。改位置、宽度、预设形状或裁切用 `geometry`。框高变化单独加 `height`，登记目标高。贴页底的来源框随高度上移时同时加 `geometry`。字号、段落和文本框属性用 `text_style`，填充描边用 `fill_stroke`，层序用 `order`，部件引用用 `relationships`，新对象用 `["add"]`。组内替换标清组层级和子对象。默认按保存基线，获准统一样式才用 `normalize_style: true` 并登记相应权限。

`exception` 记录特定样式或线宽的实际授权，例外随对象和页。单项几何规则用 `rule_exceptions` 写 `value`、`reason` 和 `authorization`。字段可包括 `heading_gap_pt`、`textbox_insets_pt`（只列允许改变的边）、`summary_bottom_pt`，严格局改可另用 `source_bottom_pt`。历史合同与特殊保存差异见[文件诊断](diagnostics.md#原生数据与文件备用检查)。

## 文本与段落

- 原生页首和封面用 `header`、`heading`、`cover_title`、`presenter`、`affiliation`、`date`、`cover_kicker`，校区可留空。新建普通框填 `native_textbox: true`，核 `txBox`、顶锚、可折行、`spAutoFit` 及[默认内边距](authoring.md#强制与条件必做)。占位符查 `p:ph`。固定标签查 `noAutofit`。替换保持组内相对叠放顺序。独立标题、要点、说明分别登记形状 ID 和各自的 `text`。交付时逐个匹配原生框、文字及位置；同一框内的换行或段落不能代替已登记的独立对象。
- 对需要后台按字形收紧的独立左对齐单行框，可登记 `fit_width: true`、`native_textbox: true` 和完整 `text`。先在列宽上限内建框，测量时保留左沿。多行列宽、居中或右对齐对象和模板对象不走此入口。需要验收固定宽值时，在校准后记录 `width_pt`。
- 按用途选 `body`、`group`、`main_column_heading`、`subheading`、`figure_title`、`source`、`local_result`、`structural_output`、`result` 或 `summary`。历史 `caption`、`short_body` 可沿授权基线。独立单行读数按相应角色注明行距例外。正文用 `text` 核字串，获准留 `202930` 字色时登记 `text_rgb` 及理由。保留原稿有效字体、字号、字重，改动限于授权对象。
- 正文统一 2 倍时登记 `line_spacing: 2.0` 与 `exception`。左签配独立单行用 `left_single`，首段实排单行、随后还有段落用 `left_multiline`。两者登记 `title_id` 并看实页折行。连续自然折行用普通 `body`，避免混同行距。独立共同工况用 `independent_condition`、原生 Ø，需核 22.5 pt 悬挂时填 `bullet_hang_pt: 22.5`。
- 并列正文随直接上级写 `title_id`，同级用同名 `peer_group`，真正独立或步骤分别用 `body_usage: independent` 或 `procedure`。工况与下方说明可分组。原生符号用 `bullet: "Ø"` 或 `"n"` 配 `bullet_font: "Wingdings"`。独立色标旁普通文本作上级时，下级附 `title_id` 和 `exception`。获准无标记登记 `bullet: "none"`、显式 `buNone` 与沿用理由。无标记的读法小标题用 `subheading`。实页看箭头后首字、同级标记、工况与下方题签。
- 旧合同单列 bold 数组仅核字重种类，不核次数、顺序或落点。上下标按顺序写 `baseline_runs`，如 `{"text":"2","baseline":-25000}`。精确强调必须用 `emphasis_runs` 记录 `text`、`text_rgb`、`bold`，重复文字用一基 `occurrence`。同样式 run 拆分可通；仅当旧合同 text_rgb 与 bold 都是等长多项数组，才另核去重后颜色与字重组合的首次出现顺序，不能证明强调了正确的文字。
- 每页至多一个新 `source`，保持单段、无手动折行。无独立页脚时量自然框底到物理页底，允许 0.25 pt 文件舍入。独立页脚按[实物边界](templates.md#正文下边界与页脚)核与横线、校训和页码的距离。

### 普通方块段落

适用情况见[图文层级](authoring.md#图文层级与版式)。以下按普通 1.5 倍行距，左边距和悬挂各 22.5 pt，正文为独立字形 run。只在左签右文的适用条件下采用 1.2 倍。

```xml
<a:pPr marL="285750" indent="-285750" algn="l">
  <a:lnSpc><a:spcPct val="150000"/></a:lnSpc>
  <a:spcBef><a:spcPts val="0"/></a:spcBef>
  <a:spcAft><a:spcPts val="0"/></a:spcAft>
  <a:buFont typeface="Wingdings" panose="05000000000000000000" charset="0"/>
  <a:buChar char="n"/>
</a:pPr>
```

## 题签、图片与边界

| 对象 | 登记与回读 |
| --- | --- |
| 固定题签 | `dark_label`、`pale_label`、`pale_long_label` 均登记 `height_pt`。通栏矩形另核 `geometry: "rect"`、`position_pt.x` 及 `width_pt` 与框齐边。贴框加 `frame_id`，核中心与框顶中点，容许 0.25 pt 舍入。有认可尺寸、自由轮廓或改形时登记具体 `exception` 和实测宽高。 |
| 圆端、序号、渐变 | 半圆端签用 `capsule: true` 核 `roundRect` 和 `adj=50000`。同用途主题浅色矩形和圆端签同高，可用 `peer_group`。方块序号用 `dark_label` 及 `geometry: "rect"`，圆号用 `ellipse` 并核等宽高。配套压力签登记 `font_pt: 18` 与理由。独立渐变条用 `gradient_label`，实页核深色端字形、透明过渡和证据组关系。编号底板用无字 `shape`，型式按 `blue_body.numbered_evidence`，实页核描边方向。 |
| 局部小结与灰条 | 局部浅色长条用 `pale_long_label`，核主题浅色、直角、固定框、双居中及边距。全页灰条用 `summary_label` 和 `position_pt.y`，按 `blue_body.single_line_summary_top_pt` 或认可锚点。多行固定下沿，发生自然折行填 `summary_multiline: true` 并查实页。 |
| 图题 | `figure_title` 加 `figure_ids` 关联一张或一组本页证据。核 20 pt、原生居中、与联合横向边界同中心，且与每张所属图无交叠。 |
| 外框与净距 | 普通正文证据组无填充外框用 `frame`。新建外框、规范化样式或改描边时，按适用模板核对实线色。受保护基准与通用默认使用 `#C1CCD6`，`stroke_rgb` 可省略或显式登记同色。自带模板以本稿登记的 frame 色为准。新增或改描边的无填充矩形要登记用途。图中定位、编号底板和纯装饰形状可用 `shape`，注明 `outline_usage` 为 `locator`、`numbered_evidence` 或 `decoration` 并在 `exception` 记实际用途，实页复核。用 `bottom_text_ids` 登记各列最末普通文本框，净距量到框内侧（扣半线宽）。若末项为固定小结条，另量小结条与前文和外框。对象间几何净距可登记 `gaps` 的 `above`、`below`、`min_pt`、`max_pt`。另查末行可见净距。 |

## 线、箭头与分隔

- 普通线用 `divider`，获准变宽的线或框登记 `line_pt` 及原因。定位引线 `leader` 和联动 `connector` 登记 `arrow_ends.head`、`arrow_ends.tail`（无箭头为 `none`）。连接符加 `attachments.start` 与 `attachments.end`，核 `a:stCxn`、`a:endCxn` 均指向本页对象。宽体箭头用 `flow_arrow` 与预设 `geometry`。
- 固定流程节点用 `flow_node`，`node_text_role` 取 `body` 或 `group`，使用单倍、双居中、固定框。字重等不同于所选角色时登记实际值和 `exception`。
- 分隔线用 `group_spacing`，如 `{"axis":"y","before":[4,5],"after":[7,8,9]}`。对线的近远侧和两组联合边界量几何，成员不含线本身。移动线或仅相邻组变化时同时登记两组。获准不等距用 `group_spacing.exemption`，线宽例外另记。旋转顶层用外接界，未解析嵌套几何作待验，数值只吸收 1 EMU 舍入。诊断及 `visible_spacing` 的像素量测见[组间灰线实测](diagnostics.md#组间灰线实测)。

## 图表与表格

图表登记 `chart`，常规 OOXML 图表同时登记 `chart_cache`，按缓存出现顺序列各组数值。ChartEx 缓存走应用核验。项目授权单一字体用 `chart_font` 与 `exception`。表格登记 `table`，新制表的 `table_header_rows` 以 1 为首行、无表头填空。认可的填色行用 `table_filled_rows`，值须在表头范围，旧 `filled_header_tables` 仍可读。字级与色样见[制作规格](authoring.md#强制与条件必做)，文件核数据与关系见[原生数据](diagnostics.md#原生数据与文件备用检查)。

其余对象按需用 `picture`、`group_container` 或无字 `shape`。PPTX 每 pt 为 12700 EMU，Artifact Tool 每 pt 为 4/3 CSS px。行距 1.5 倍为 `spcPct=150000`。

## 验收细节

[严格文件检查](tools.md#严格文件检查) · [组间灰线实测](diagnostics.md#组间灰线实测) · [原生数据与文件备用检查](diagnostics.md#原生数据与文件备用检查) · [文本框自然高度](diagnostics.md#文本框自然高度) · [实页与实键记录](diagnostics.md#实页与实键记录)
