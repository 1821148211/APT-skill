# 改稿页映射

## 结构性改稿

换模板、增删页、重排时，分别记录旧稿和新稿 SHA-256、新旧实际放映页序，以及覆盖所有实际页的映射。用 `null` 表示新增或删除的一端，变更页要有用途。允许变化的字段使用 `content`、`layout`、`notes`、`relationships`、`visibility`，按当次范围填写。工具先核可到达的关系目标与有效部件类型，再比较未获准改变的页正文、备注、版式与母版关系、图片及数据等依赖，以及实际放映顺序。换模板获准改变版式时，另核目标模板的校徽、母版和版面，以及必须保留的可见内容与原生可编辑对象。自定义放映交由实际应用确认。

```powershell
python -B -X utf8 scripts/structural_revision.py 原稿.pptx 工作稿.pptx 页映射.json
```

页映射顶层含 `baseline_sha256`、`revised_sha256`、`baseline_show_order`、`revised_show_order` 和 `pages`。若本次获准改全局属性，另用 allow_global 对象登记 slide_size、default_text_style、show_settings 或 embedded_fonts，值为具体授权理由。未登记的全局变化报告失败。逐项报告改了什么，并将仅文件语义检查与实页验收分别记录。例如旧第 3 页因添加导读成为新第 4 页，映射行可写 `{"old":3,"new":4,"purpose":"增加导读后顺移","allow":[]}`。新增页也要记录其正文、备注、图表数据和公开用途的核对结果。页图映射通过后再按[收件人副本](recipient-delivery.md#从工作稿到收件人副本)的流程处理。
