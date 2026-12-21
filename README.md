# 会员空间平台 · 16:9 演示文稿母版与 16 种版式（S2-BRAND-014）

> 本仓库为「会员空间平台」（产业资源连接平台）16:9 演示文稿母版系统与自动化验证工程，交付 `.pptx` 完整示范含指南文件、`.potx` 纯净母版、独立 5 页使用指南及参数化视觉资产生成脚本。

---

## 一、核心交付物清单（Deliverables）

| 交付物 | 路径 | 说明 |
| :--- | :--- | :--- |
| 完整演示模板 + 16 示范页 + 5 页指南 | `output/会员空间平台-16x9模板与使用指南.pptx` | 16:9 (33.867cm × 19.05cm)，含 16 种已命名母版版式与 21 页完整内容（16 页版式示范 + 5 页使用指南） |
| 纯净母版模板 (.potx) | `output/会员空间平台-16x9模板.potx` | PowerPoint 官方模板格式（`template.main+xml`），含 Slide Master 与全部 16 种版式及封面占位页 |
| 独立 5 页使用指南 | `output/会员空间平台-5页使用指南.pptx` | 版式选择、文字量上限、图片裁切、图表用色、常见错误对比 |
| 色彩系统对照表 | `docs/color_system.csv` | Theme 12 槽位 + 8 色数据可视化分类色板，附 WCAG 对比度与用途说明 |
| 文档版使用指南 | `docs/USAGE_GUIDE.md` | 5 章规范与跨平台字体回退对照表（macOS / Windows / Linux） |
| 品牌向量图标（24×24） | `assets/icons/svg/*.svg` & `png/*.png` | 6 枚 24×24 `currentColor` 极简线性品牌图标（零硬编码色值）及 2 倍图 |
| 参数化色板配置 | `config/brand_palette.json` | 集中管理 12 主题槽位、8 数据色与字体回退，修改后一键重生成全部产物 |

---

## 二、母版与 16 种已命名版式（AC1 & AC4）

所有版式的**可编辑文字全部绑定为真实 OOXML `<p:ph>` 占位符**，页脚包含 `会员空间平台`（`ftr` idx=11）与自动页码（`sldNum` idx=12）。

| # | 版式名称 | 核心用途 | 占位符结构摘要 |
| :--- | :--- | :--- | :--- |
| 01 | `封面` | 文档封面 | `ctrTitle` 主标题、`subTitle` 副标题、`body` 阶段/版本元数据、页脚+页码 |
| 02 | `目录` | 章节导览 | `title`、6× `body`（左/右两列编号与章节标题）、页脚+页码 |
| 03 | `章节页` | 篇章分隔 | `title` 章节编号与标题、`subTitle` 核心导语、页脚+页码 |
| 04 | `标题加正文` | 标准叙事页 | `title`、`subTitle`、`body` 正文要点区、页脚+页码 |
| 05 | `两栏` | 双维度并列对比 | `title`、左栏 `body`、右栏 `body`、页脚+页码 |
| 06 | `三栏卡片` | 三要点/能力卡片 | `title`、`subTitle`、3× 并列卡片 `body`、页脚+页码 |
| 07 | `左图右文` | 图文混排说明 | `title`、左侧 `pic` 图片占位符、右侧 `body`、页脚+页码 |
| 08 | `全幅图片` | 全屏视觉封面/案例 | 全幅 `pic` 背景占位符、底部叠加 `title` + `body`、页脚+页码 |
| 09 | `关键数字大字报` | KPI 核心指标速览 | `title`、3× 大字数值 `body` + 3× 说明 `body` + 底部洞察 `body` |
| 10 | `柱状图` | 分类对比柱状图 | `title`、原生可编辑 `chart`（`COLUMN_CLUSTERED`）、右侧 `body` 结论 |
| 11 | `折线图` | 趋势演进折线图 | `title`、原生可编辑 `chart`（`LINE_MARKERS`）、右侧 `body` 结论 |
| 12 | `环形图` | 结构占比环形图 | `title`、原生可编辑 `chart`（`DOUGHNUT`）、右侧 `body` 结论 |
| 13 | `表格` | 结构化对比矩阵 | `title`、原生可编辑 `tbl` 表格占位符、底部 `body` 注脚 |
| 14 | `时间线` | 阶段里程碑推进 | `title`、`subTitle`、4× 里程碑卡片 `body` |
| 15 | `流程图` | 端到端业务闭环 | `title`、`subTitle`、5× 流程节点卡片 `body` |
| 16 | `结束页` | 收尾致谢与联系 | `ctrTitle`、`subTitle`、页脚+页码 |

> 说明：16 种版式清单截图见 [00_16_named_layouts_list.png](docs/screenshots/00_16_named_layouts_list.png)，封面实测缩略图见 [01_cover_quicklook.png](docs/screenshots/01_cover_quicklook.png)。

---

## 三、主题色 12 槽位与字体回退方案（AC2 & AC3）

`ppt/theme/theme1.xml` 已完整写入 12 个 `<a:clrScheme>` 槽位，并与 `docs/color_system.csv` 及 3 张图表序列色严格一致（见 [00_12_theme_colors.png](docs/screenshots/00_12_theme_colors.png)）：

- **Dark/Light 槽位**：`dk1=#1D2129`（正文主黑，对白对比度 15.9:1）、`lt1=#FFFFFF`（纯白画布）、`dk2=#0D2B52`（品牌深海蓝）、`lt2=#F2F5FA`（浅灰蓝卡片底色）
- **Accent 1–6 & Links**：`accent1=#0052D9`、`accent2=#0E8A78`、`accent3=#D97706`、`accent4=#5E4AE3`、`accent5=#0284C7`、`accent6=#16A34A`、`hlink=#0052D9`、`folHlink=#4C3B9E`
- **数据可视化 8 色序列**：`#0052D9` → `#0E8A78` → `#D97706` → `#5E4AE3` → `#0284C7` → `#16A34A` → `#DC2626` → `#4E5969`
- **字体栈与跨平台回退**：
  - macOS 首选：`PingFang SC`（中文）/ `Inter`（西文与等宽数字）
  - Windows 回退：`Microsoft YaHei`（微软雅黑）/ `Segoe UI`
  - Linux / CI 回退：`Noto Sans CJK SC` / `Liberation Sans`

---

## 四、参数化一键同步企业色号（如何替换为买家最终主色）

本工程不绑定任何不可替换的硬编码色值。若需切换为 `S1-BRAND-001` 最终审定品牌色，只需修改 [config/brand_palette.json](config/brand_palette.json) 并重新生成全部文件：

```bash
# 1. 安装依赖（均采用 MIT / BSD / MIT-CMU 宽松开源协议）
python3 -m venv .venv
.venv/bin/pip install -e ".[dev]"

# 2. 编辑 config/brand_palette.json 后一键重建 + 运行全部校验
bash scripts/verify.sh
```

完整校验包含：`build_template.py`（重建全部交付物）、`ruff check`、`pytest -v`、`verify_ooxml.py`（OOXML 校验）、`check_licenses.py`（依赖开源协议审计）以及 `render_previews.py`（预览渲染）。GitHub Actions CI 额外运行 headless LibreOffice + Poppler，验证 `.pptx`（21 页）、`.potx`（1 页）与独立指南 `.pptx`（5 页）的真实跨平台渲染。
