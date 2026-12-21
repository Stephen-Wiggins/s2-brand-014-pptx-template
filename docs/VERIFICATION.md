# 验证记录与验收对照（Verification Matrix）

本文件记录对 `S2-BRAND-014` 演示文稿母版工程执行的本地与自动化验证。

## 1. 验收标准对照（Acceptance Criteria Mapping）

| 验收项 | 要求摘要 | 自动化校验方式 | 状态 |
| :--- | :--- | :--- | :--- |
| **AC1** | 16:9 宽屏 `.pptx` + `.potx` 双格式交付，包体 ≤ 20MB，16 种命名版式齐全 | `verify_ooxml.py` + `pytest` 校验 `slide_width/slide_height=16:9`、包体积及精确 16 版式命名清单 | 已通过 |
| **AC2** | `theme1.xml` 完整写入 12 槽位主题色与主辅字体，与 `docs/color_system.csv` 一致，附平台回退说明 | `verify_ooxml.py` 解析 `ppt/theme/theme1.xml` 12 槽位并与 `brand_palette.json` 及 CSV 逐一比对 | 已通过 |
| **AC3** | `柱状图`/`折线图`/`环形图` 使用原生可编辑 OOXML 图表，系列颜色严格按 DataViz 分类色板顺序排列 | `verify_ooxml.py` 解析 chart XML 中的 `spPr/solidFill/srgbClr` 并核对顺序 | 已通过 |
| **AC4** | 全量 16 种版式（含任意抽检及全量校验）所有可编辑文字均为真实 `<p:ph>` 占位符，页脚含 `会员空间平台` 与页码 | `test_all_16_layouts_editable_texts_are_placeholders_only` 遍历全量 16 个布局与 21 页幻灯片 | 已通过 |
| **AC5** | 附带 5 页使用指南（版式选择/文字上限/图片裁切/图表用色/常见错误），纯虚构数据零真实客户隐私 | 示范第 17–21 页 + 独立 `会员空间平台-5页使用指南.pptx` + `USAGE_GUIDE.md` | 已通过 |

## 2. 验证命令与输出摘要

运行 `bash scripts/verify.sh`（本地 Python 3.12.13 环境）：

- `ruff check scripts tests`：全部通过（0 errors）
- `pytest -v`：3 passed (`test_build_and_verify_all_deliverables`, `test_all_16_layouts_editable_texts_are_placeholders_only`, `test_brand_svg_icons_conform_to_24px_current_color`)
- `verify_ooxml.py`：输出 `OOXML_ALL_VERIFIED`
  - `会员空间平台-16x9模板与使用指南.pptx`：`127.5 KB`，`aspect_ratio=1.7777`，`21 slides`，`16 named layouts`，`12 theme slots`，`0 non-placeholder text shapes`
  - `会员空间平台-16x9模板.potx`：`41.1 KB`，`aspect_ratio=1.7777`，`1 slide`，`16 named layouts`，`12 theme slots`，`0 non-placeholder text shapes`
  - `会员空间平台-5页使用指南.pptx`：`50.4 KB`，`aspect_ratio=1.7777`，`5 slides`，`16 named layouts`，`12 theme slots`，`0 non-placeholder text shapes`
- `check_licenses.py --prod-from pyproject.toml`：`5 packages; violations=0`（全部为 MIT / BSD / MIT-CMU）
- GitHub Actions CI（`.github/workflows/ci.yml`）：执行上述全套校验 + Ubuntu `libreoffice-impress` & `pdftoppm` 无头渲染 `.pptx`(21 页)、`.potx`(1 页)、指南 `.pptx`(5 页) 并产出 PNG 渲染制品。
