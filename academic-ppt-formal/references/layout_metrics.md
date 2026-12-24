# 定量起排与复测

用 run.py measure_slide_layout 文件.pptx --slide 3 读实际边界，换成目标页号。原生封面、导读、页脚和已认可手调按原位置。新排版心、条高、字体与内边距看[层级表](authoring.md)。

框位置和可见字形分开核。配套页眉线下约 11 pt 起排总述，标题条到直属正文框从 5.35 pt 净距起看。对照组先对齐同级图、标题和读数，再按实际字高调整组内外间隔。分隔线取两组可见边界之间的中点。用 run.py measure_row_centers --help 和 run.py measure_pdf_edges --help 查实测参数。
