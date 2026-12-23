<div align="center">

# PPT Design Studio (`ppt-design-studio`)

**确定性 6 阶段 PowerPoint (`.pptx`) 工程化设计与自动化审计 Skill**

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![PowerPoint](https://img.shields.io/badge/PowerPoint-OOXML%20%2B%20COM-B7472A?style=flat-square&logo=microsoftpowerpoint&logoColor=white)](https://learn.microsoft.com/en-us/office/open-xml/)
[![Languages](https://img.shields.io/badge/Languages-ZH%20%7C%20EN%20%7C%20EN--ZH%20%7C%20ZH--EN-1D72B1?style=flat-square)](#核心能力)
[![Audit](https://img.shields.io/badge/QA%20Audit-8--Rule%20Automated-1F4E46?style=flat-square)](#六阶段确定性工作流)
[![Typography](https://img.shields.io/badge/Typography-H1--H5%20%2B%20Good%20Rag-25264B?style=flat-square)](#八条核心铁律)

<p>
  <img src="resources/icon_cache/ph__blueprint__1B56B6_256.png" width="36" alt="Blueprint" />
  &nbsp;&nbsp;
  <img src="resources/icon_cache/ph__stack__2E96D8_256.png" width="36" alt="Stack" />
  &nbsp;&nbsp;
  <img src="resources/icon_cache/ph__buildings__132A88_256.png" width="36" alt="Buildings" />
  &nbsp;&nbsp;
  <img src="resources/icon_cache/ph__target__E58E0B_256.png" width="36" alt="Target" />
  &nbsp;&nbsp;
  <img src="resources/icon_cache/ph__brain__2E96D8_256.png" width="36" alt="Brain" />
  &nbsp;&nbsp;
  <img src="resources/icon_cache/ph__trophy__132A88_256.png" width="36" alt="Trophy" />
</p>

</div>

---

## 核心能力

- **四大作业模式**：覆盖从零新建、整套重构、单页无损精修到 `500MB+` 超大母版零损耗替换。
- **多源文档一键事实抽取（Stage 0）**：通过 `scripts/extract_sources.py` 将 `.pdf` / `.docx` / `.xlsx` / `.pptx` / `.md` / `.csv` / `.html` 自动解析为结构化 `FACT_SOURCES` 清单与指标锚点，直接对接 `strict` 事实核查。
- **12 列瑞士模块化栅格 + Gestalt / CRAP 视觉原则**：告别“AI 味胶囊堆砌、重灰底板、隐形阴影与伪工程线”。
- **双语严格锁定与 Good Rag 断行控制**：OOXML `<a:latin>` / `<a:ea>` / `<a:cs>` 字体硬锁定、`H1–H5 + note` 字阶体系（`H2` 零漂移）、禁末行孤字与阶梯边缘。
- **原生可编辑图形与数据图表**：纯矢量 `p:cxnSp` 连接线、原生 `<c:chart>` 数据图表与 Iconify 多库图标缓存（`ph` / `lucide` / `tabler` / `icon-park-outline`）。
- **COM 安全紧贴渲染 + 8 项自动化审计**：PowerPoint COM 实测字框紧贴收缩、导出高清 PNG + 拼图总览，配合 `qa_audit.py` 0 违规放行。

| 模式 | 适用场景 | 关键机制 |
| :--- | :--- | :--- |
| **Mode A** | 从零新建整套 PPT | `8+` 页强制先出 3 页异构样张锁定 Visual DNA |
| **Mode B** | 整套旧稿视觉重构 | 先提取原文清单（`extract_deck_copy_manifest`），严守 `strict` 事实保真 |
| **Mode B+** | 局部页面原地精修 | `--fit-slides` + `--assert-safe-mutation` 保护未改动页 |
| **Mode B++** | `500MB+` 超大文件无损换图标 | `scripts/patch_icons_inplace.py` 零损耗二进制级替换 |

---

## 六阶段确定性工作流

```mermaid
flowchart LR
    S0["Stage 0<br/>分诊与语种/事实锁定<br/>Mode A / B / B+ / B++"]
    S1["Stage 1<br/>Style Token 解析<br/>内置预设 / 参考稿提取"]
    S2["Stage 2<br/>设计蓝图与关系路由<br/>12列瑞士栅格 + 页面节奏"]
    S3["Stage 3<br/>确定性工程构建<br/>pptx_core + infographics + icons"]
    S4["Stage 4<br/>COM 紧贴与高清渲染<br/>com_fit_and_render.py"]
    S5["Stage 5<br/>双层 QA 与减法终审<br/>8项自动审计 + 视觉核验"]

    S0 --> S1 --> S2 --> S3 --> S4 --> S5
    S5 -.->|"发现溢出/违规 (≤2轮)"| S3
```

---

## 内置 5 套 Style Token 预设

位于 [`resources/styles/`](resources/styles/)，也支持从任意参考 `.pptx` / PDF / 截图提取自定义 Style Token JSON：

| 预设 ID | 视觉定位 | 画布 / 表面 | 主色 / 辅色 / 点缀 |
| :--- | :--- | :--- | :--- |
| `swiss-light-blue` | 瑞士浅蓝编辑风 | ![](https://img.shields.io/badge/Canvas-%23FFFFFF-FFFFFF?style=flat-square) ![](https://img.shields.io/badge/Surface-%23F4F7FA-F4F7FA?style=flat-square) | ![](https://img.shields.io/badge/Primary-%232C9FD9-2C9FD9?style=flat-square) ![](https://img.shields.io/badge/Secondary-%231A6EA8-1A6EA8?style=flat-square) ![](https://img.shields.io/badge/Accent-%230EA5E9-0EA5E9?style=flat-square) |
| `institutional-navy` | 机构藏青（克制 B2B） | ![](https://img.shields.io/badge/Canvas-%23FFFFFF-FFFFFF?style=flat-square) ![](https://img.shields.io/badge/Surface-%23F4F5F7-F4F5F7?style=flat-square) | ![](https://img.shields.io/badge/Primary-%2325264B-25264B?style=flat-square) ![](https://img.shields.io/badge/Secondary-%232D3A7F-2D3A7F?style=flat-square) ![](https://img.shields.io/badge/Accent-%231D72B1-1D72B1?style=flat-square) |
| `dark-tech-cyan` | 深色科技发布会 | ![](https://img.shields.io/badge/Canvas-%230B1120-0B1120?style=flat-square) ![](https://img.shields.io/badge/Surface-%23131C31-131C31?style=flat-square) | ![](https://img.shields.io/badge/Primary-%2322D3EE-22D3EE?style=flat-square) ![](https://img.shields.io/badge/Secondary-%230891B2-0891B2?style=flat-square) ![](https://img.shields.io/badge/Accent-%2338BDF8-38BDF8?style=flat-square) |
| `editorial-warm-sand` | 暖砂编辑与森林绿 | ![](https://img.shields.io/badge/Canvas-%23FBF8F3-FBF8F3?style=flat-square) ![](https://img.shields.io/badge/Surface-%23F2ECE1-F2ECE1?style=flat-square) | ![](https://img.shields.io/badge/Primary-%23B45309-B45309?style=flat-square) ![](https://img.shields.io/badge/Secondary-%231F4E46-1F4E46?style=flat-square) ![](https://img.shields.io/badge/Accent-%23D97706-D97706?style=flat-square) |
| `minimal-consulting-mono` | 极简咨询黑白灰 | ![](https://img.shields.io/badge/Canvas-%23FFFFFF-FFFFFF?style=flat-square) ![](https://img.shields.io/badge/Surface-%23F7F7F8-F7F7F8?style=flat-square) | ![](https://img.shields.io/badge/Primary-%23111827-111827?style=flat-square) ![](https://img.shields.io/badge/Secondary-%23374151-374151?style=flat-square) ![](https://img.shields.io/badge/Accent-%232563EB-2563EB?style=flat-square) |

---

## 八条核心铁律

1. **双语 OOXML 字体硬锁定**：同步锁定 `<a:latin>` / `<a:ea>` / `<a:cs>`，杜绝中文字体静默回退宋体。
2. **全局 `H1–H5 + note` 字阶锁定与 `H2` 零漂移**：内容页主标 `H2` 漂移 `>0.2pt` 直接判 QA 失败。
3. **顶部锚定、双语对称与 Good Rag 断行**：双语副标强制上下两行叠排；严禁末行 1 英文词 / 1–2 中文单字孤行（末行 `≥ 25%` 栏宽）、禁 3 行以上阶梯边缘、中英文语义粘连与数字+单位不拆、字距微调限 `±20`（1/1000 em）。
4. **严格事实保真（`copy_policy = strict`）**：零脑补人名、数据、年份与卖点；实证摄影严禁用 AI 图替代。
5. **去 AI 味、零阴影扁平与纯矢量线**：禁用胶囊堆砌、图标小方框、细矩形充当分割线与隐形主题阴影；每页图标 `≤ 6–8` 枚、保留 `≥ 25%–35%` 呼吸留白。
6. **素材优先级与画布洁净**：`高清实拍 > 氛围底图 > 矢量线稿 > 几何信息图`，严禁拉伸变形与越界图层。
7. **COM 安全紧贴与无损版本化**：永远通过 `next_version_path()` 输出新版本，绝不覆盖原稿。
8. **冲突优先级**：`事实保真 > 可访问性与原生可编辑 > 页面语义 > 风格语法 > 装饰`。

---

## 目录结构

```text
ppt-design-studio/
├── SKILL.md                                           # Skill 主规范（入口）
├── README.md                                          # 项目说明文档
├── references/                                        # 按需加载的设计与工程参考
│   ├── design_principles_and_references.md            # Gestalt/CRAP、12列栅格与灵感体系
│   ├── layout_and_infographic_catalog.md              # 版式目录、H1–H5 字阶表与字数预算
│   ├── style_extraction_guide.md                      # Style Token 提取指南
│   └── engineering_gotchas_and_inplace_editing.md     # Mode B+/B++ 与 OOXML 避坑手册
├── resources/
│   ├── styles/                                        # 5 套内置 Style Token JSON
│   └── icon_cache/                                    # 500+ 本地缓存 SVG/PNG 矢量图标
└── scripts/                                           # 确定性构建、渲染与审计工具链
    ├── extract_sources.py                             # Stage 0 多格式文档事实抽取（PDF/DOCX/XLSX/PPTX 等）
    ├── pptx_core.py                                   # 核心封装、双语锁字与版本管理
    ├── infographics.py                                # 原生可编辑矢量信息图组件库
    ├── icons.py                                       # Iconify 多库批量预取与渲染引擎
    ├── style_loader.py                                # Style Token 校验与提取 CLI
    ├── com_fit_and_render.py                          # PowerPoint COM 紧贴与高清导出
    ├── qa_audit.py                                    # 8 项自动化 QA 审计器
    └── patch_icons_inplace.py                         # 500MB+ 大文件无损图标补丁
```

---

## 快速上手（CLI 工具链）

### 0. 多源文档抽取 `FACT_SOURCES`（PDF / Word / Excel / PPTX / Markdown）
```powershell
python scripts/extract_sources.py `
  --inputs ./client_docs report.pdf data.xlsx `
  --out-json fact_sources.json `
  --out-md fact_sources.md
```

### 1. 校验 Style Token
```powershell
python scripts/style_loader.py validate resources/styles/institutional-navy.json
```

### 2. COM 紧贴收缩并渲染高清预览 + 拼图总览
```powershell
python scripts/com_fit_and_render.py `
  --input stage1.pptx `
  --output final_v1.pptx `
  --style institutional-navy `
  --render-dir ./preview_png `
  --montage --verify-editable --assert-safe-mutation
```

### 3. 运行 8 项自动化 QA 审计
```powershell
python scripts/qa_audit.py `
  --pptx final_v1.pptx `
  --style institutional-navy `
  --lang-mode en-zh `
  --source-copy manifest.json `
  --copy-policy strict `
  --out-json audit.json
```

---

<div align="center">
  <sub>Built for deterministic, publication-grade PowerPoint engineering.</sub>
</div>
