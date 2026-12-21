# Implementation Plan: 小恐龙公文排版助手（KongLongGongWen）国标合规修复与专业公文能力升级

## Overview

基于开源项目 `xkonglong/gw`（私有 fork：`XeroChina/KongLongGongWen`，.NET Framework 4.8 VSTO Word/WPS 加载项）的源码审计结果，本规划旨在解决两类核心问题：

1. **红框核心区（`文字格式` 分组）的 GB/T 9704—2012《党政机关公文格式》合规缺陷修复**：纠正全角句点、标题顶格、西文数字字体被覆盖、无法清除加粗/斜体、字体全局替换误伤一级标题等源码级问题；
2. **对标主流 Word 公文管理插件（易公文、思享公文排版、公文处理助手、快点公文、WPS 公文模式）的能力升级**：将插件从“零散快捷按钮工具”演进为“严格合规、支持一键智能排版、全要素模板、表格图片规范化、国标体检脱敏与批量归档”的专业公文插件。

> **说明**：本次为规划阶段（`/planning-and-task-breakdown`），仅产出 `tasks/plan.md` 与 `tasks/todo.md`，不修改业务代码。待用户确认 Open Questions 后再克隆仓库并启动 Phase 1 开发。

---

## 一、红框内默认格式 vs GB/T 9704—2012 国标合规审计

> **总体结论**：红框（`Ribbon.xml` 中 `group3`“文字格式”前部）的**序数体系与默认字体族框架大体对标国标**，但经 `xkonglong/gw` 最新 `main` 分支源码逐行核查，**存在多处明确不符合国标或极易造成排版事故的实现缺陷**。

| 红框控件 | 源码位置 | 当前默认实现 | 是否符合 GB/T 9704—2012 | 具体问题与国标依据 |
| :--- | :--- | :--- | :--- | :--- |
| **`正文`** | `src/Properties/Settings.settings` L41-43；`src/Ribbon1.Fonts.cs` L13-27, L109-123 | `仿宋, 15.75pt`（经 `FormatFontSize` 四舍五入为 `16pt` / 三号），取消编号与大纲级别 | **部分符合（有缺陷）** | 字体字号符合国标三号仿宋底线（但机关实务常要求 `仿宋_GB2312` 或 `方正仿宋_GBK`）。**3 处实现缺陷**：① `SetFont()` 执行 `Selection.Font.Name = myFont.Name`，连带覆盖西文/数字的 `Times New Roman`；② 仅写 `if (myFont.Bold) Bold = 1;` 与 `if (myFont.Italic) Italic = 1;`，缺 `else = 0`，**无法清除原段落的加粗/斜体**；③ `BtnNormal_Click` 未设置首行缩进 2 字符、两端对齐、段前段后 0 及固定行距（且 `允许行间距` 默认 `False`）。 |
| **`1 标题一、`** | `src/Properties/Settings.settings` L29-31；`src/Ribbon1.Fonts.cs` L45-49, L100-107；`src/Ribbon1.Styles.cs` L107-124 | `黑体, 15.75pt`（16pt/三号，不加粗），`%1、`，`OutlineLevel1` | **字形符合，缩进违规** | 字体字号与序数 `一、` 符合条款 7.3.3。**违规/缺陷**：`SetTitle()` 硬编码 `TextPosition = 0; NumberPosition = 0;`，导致标题**全部顶格**，违背国标 7.3.3「每个自然段左空二字，回行顶格」。 |
| **`2 标题(一)`** | `src/Properties/Settings.settings` L32-34；`src/Ribbon1.Fonts.cs` L50-54, L91-98；`src/Ribbon1.Styles.cs` L88-105 | `楷体, 15.75pt`（16pt/三号，不加粗），代码实际插入全角 `（%1）`，`OutlineLevel2` | **字形符合，缩进违规** | 字体字号严格符合 GB/T 9704—2012 原文（不加粗；注：部分机关实务习惯二级楷体加粗，应做可选预设）。**违规/缺陷**：① 同样硬编码顶格（`TextPosition = 0; NumberPosition = 0;`）；② UI 标签 `标题(一)` 为半角括号，与实际插入的全角括号 `（一）` 不一致。 |
| **`3 标题1.`** | `src/Properties/Settings.settings` L35-37；`src/Ribbon1.Fonts.cs` L55-58, L82-89；`src/Ribbon1.Styles.cs` L70-86 | `仿宋, 15.75pt`（16pt/三号，不加粗），**`"%1．"`**，`OutlineLevel3` | **明确不符合国标** | 字体字号（不加粗）符合国标原文（实务中常见三级仿宋加粗，宜作可选预设）。**直接违规/缺陷**：① **源码 `Ribbon1.Fonts.cs` L56 与 `Ribbon1.Styles.cs` L81 写入了全角句点 `"%1．"`（U+FF0E）**，违背国标 7.3.3 的**半角下脚点 `.`（U+002E）**；② 同样硬编码顶格；③ 每次点击 `ListTemplates.Add()` 创建孤立编号列表，无多级联动且跨 Word/WPS/OA 极易错乱；④ 不支持公文高频的“段内标题”（仅句号前文字套标题格式，句号后保持正文仿宋）。 |
| **`4 标题(1)`** | `src/Properties/Settings.settings` L38-40；`src/Ribbon1.Fonts.cs` L59-62, L73-80；`src/Ribbon1.Styles.cs` L52-68 | `仿宋, 15.75pt`（16pt/三号，不加粗），代码实际插入全角 `（%1）`，`OutlineLevel4` | **字形符合，缩进违规** | 字体字号与序数 `（1）` 符合国标原文。**违规/缺陷**：① 硬编码顶格；② UI 标签半角括号与实际全角括号不一致；③ 与 1~3 级一样每次新建孤立编号模板，且仅提供 1~20。 |
| **`Ẹ`（着重号）** | `src/Ribbon.xml` L39；`src/Ribbon1.Fonts.cs` L180-193 | 切换 `wdEmphasisMarkUnderSolidCircle` | **非核心公文高频项** | 虽未违反国标，但在党政机关公文中极低频使用，占据核心 `文字格式` 黄金位置性价比偏低，建议收纳至二级菜单。 |
| **`H`（隐藏文字）** | `src/Ribbon.xml` L40；`src/Ribbon1.Fonts.cs` L195-206 | 切换 `Font.Hidden` | **不属于国标公文元素** | 源码提示明确写有「适用于试卷或者不需要打印的文字」。放在公文核心区极易误触，导致**打印或导出 PDF 漏字**，属于重大隐患，应移出核心区并纳入发文前体检清理项。 |
| **`字体更改`** | `src/Ribbon.xml` L45-52；`src/Ribbon1.Fonts.cs` L214-244；`src/frmFontChangeDialog.cs` | 6 组快捷互转 + 自定义字体替换对话框 | **存在误伤风险** | ① `btnFontHT2BS_Click`（`黑体 => 方正小标宋_GBK`）全局无条件替换会**误伤所有一级标题（三号黑体）**；② 缺少 `方正仿宋_GBK`、`方正楷体_GBK` 等机关常用字体互转；③ 仅替换当前正文区（遗漏页眉页脚、文本框）；④ 缺少 `UndoRecord` 事务封装。 |

### 顺带发现的关联源码缺陷（非红框但直接影响排版正确性）

- **`src/Ribbon1.Format.cs` L37-51 & L145-160**：`HasSelectionOrConfirm()` 混淆了“是否存在选区”与“用户是否确认全局执行”。无选区时用户点击确定仍返回 `true`，导致后续 `WordReplace(..., range: true)`（走 `wdFindStop`）与 `Selection.Fields.Unlink()` 仅作用于光标之后而非全文，全局清理功能实际上存在逻辑 Bug。
- **`src/frmPaperSetup.cs` L246-259**：`BtnOK_Click` 注释写有 `// ApplySettings 内部已完成 WriteSetting`，但实际代码漏调了 `WriteSetting()` 和 `IncludFonts()`，点“确定”并不会持久化页面参数和嵌入字体选项。
- **`src/Ribbon1.cs` L246-255**：`FormatFontSize()` 仅特判了 `10.5f`（五号），其它含 `.5pt` 的字号会被 `Math.Round` 误取整（例如 14.5pt/7.5pt/6.5pt）。

---

## 二、对标常见 Word 公文管理插件的差距总结

对标易公文（EZU）、思享公文排版、公文处理助手、快点公文助手及 WPS 公文模式，当前 `xkonglong/gw` 的主要差距集中在 6 个维度：

1. **一键智能公文排版引擎**：缺少自动识别主标题、主送机关、一至四级标题、段内句号前标题、附件说明、落款、成文日期、版记并一键完成全文国标排版的流水线。
2. **多套国标/单位预设方案与可靠持久化**：缺少「GB/T 9704—2012 严格版」「机关实务加粗版」「自定义单位版」一键切换；当前 `Properties.Settings` 在插件或 Office 升级后易重置（作者在 `AboutBox1.cs` 注释中也已提示此风险）。
3. **全要素公文模板与版式细节**：缺少可视化单位红头模板库、主标题梯形/菱形智能分行、附件说明与正文空行/缩进规范、落款与成文日期右对齐居中计算、版记智能沉底与双面偶数页校验、横页/附件独立页码编排。
4. **表格与图片一键规范**：完全缺少公文表格一键美化（清首行缩进、表头跨页重复、防止单行断页、撑满版心、三线表/标准网格切换）与图片去缩进居中排版。
5. **公文国标体检与发文前脱敏**：缺少侧边栏式合规检查（缺失字体检测、标题跳级/重号、标点/日期格式误用、孤行标题警告）与发文前一键清理（批注、修订痕迹、隐藏文字、文档元数据）。
6. **批量处理与现代格式导出**：缺少文件夹级多文档批量排版、批量转 PDF/OFD、按“发文字号+标题+日期”自动归档命名及多文档合并。

---

## Architecture Decisions

1. **新增 `Services/` 核心业务层**：将字体配置、国标预设、智能排版、序号重排、版头/版记/页码、表格美化、体检脱敏与批量处理逻辑从 `Ribbon1.*.cs` 中抽离为无 UI 耦合的服务类，方便单元测试与后续维护。
2. **独立 JSON 持久化配置**：将排版方案与用户偏好迁移至 `%AppData%\KongLongGongWen\presets.json`（保留旧 `Properties.Settings` 只读迁移），彻底解决 Office/插件升级导致用户配置丢失的问题。
3. **统一事务与视图保护**：所有修改文档的入口统一通过 `WordTransaction` 封装 `UndoRecord`（`StartCustomRecord`/`EndCustomRecord`）、`ScreenUpdating` 开关与异常回滚，避免异常导致界面冻结或无法一步撤销。
4. **默认预设与纯文本序号策略**：默认激活「机关实务版」预设（二级标题三号楷体加粗、三级标题三号仿宋加粗），同时保留「GB/T 9704—2012 严格版」一键切换；标题序号默认采用**纯文本序号 + 一键顺号**，并同步设置段落 `OutlineLevel1~4` 以保留导航窗格与目录能力（Word 自动编号保留为可选切换模式）。
5. **仅适配 Microsoft Word**：聚焦 Microsoft Word 宿主环境，不维护 WPS 兼容分支与降级测试，降低维护成本。
6. **最小化侵入与渐进演进**：保持 .NET Framework 4.8 VSTO + Ribbon XML 既有工程结构；每个阶段设置 Checkpoint 确保可编译、可回退。

---

## Dependency Graph

```text
Task 1: JSON 配置模型与多套国标预设 (+ WordTransaction 基座)
    │
    ├── Task 2: 红框正文/1~4级标题国标修复 & Format/PaperSetup Bug 修复
    ├── Task 3: 字体更改增强、字体自检与红框按钮优化
    │       │
    │       └── [Checkpoint 1: 基础合规稳固]
    │
    ├── Task 4: 公文要素识别与一键全文智能排版引擎
    ├── Task 5: 纯文本序号智能顺号与主标题梯形/菱形分行
    │       │
    │       └── [Checkpoint 2: 一键智能排版闭环]
    │
    ├── Task 6: 可视化单位红头模板库与附件说明生成器
    ├── Task 7: 落款成文日期排版、版记沉底与增强页码
    ├── Task 8: 一键公文表格美化与图片规范化
    │       │
    │       └── [Checkpoint 3: 全要素排版闭环]
    │
    ├── Task 9: 公文国标体检与发文前脱敏侧边栏 (TaskPane)
    └── Task 10: 文件夹级批量处理与智能归档导出 (含 OFD 适配)
            │
            └── [Checkpoint 4: 完整发布验收]
```

---

## Task List

### Phase 1: Foundation & 红框国标修复

#### Task 1: 统一 JSON 配置模型、多套国标预设与事务基座
**Description:** 建立 `Models/FormatPreset.cs`、`Services/PresetService.cs` 和 `Services/WordTransaction.cs`，将排版参数（页边距、网格、各要素中/西/数字字体、字号、加粗、缩进、行距、序号模式）从易丢失的 `Properties.Settings` 迁移到 `%AppData%\KongLongGongWen\presets.json`，并内置三套开箱预设：**默认激活「机关实务版（二级楷体加粗、三级仿宋加粗，`NumberingMode = PlainText`）」**，同时提供「GB/T 9704—2012 严格版（二/三级不加粗）」与「用户自定义」一键切换。同步修复 `frmPaperSetup.BtnOK_Click` 漏存配置与 `FormatFontSize` 取整误差。

**Acceptance criteria:**
- [ ] 可读写并校验 `presets.json`，文件损坏或缺失时自动回退至默认「机关实务版」预设，不崩溃；
- [ ] 默认激活「机关实务版」（二级楷体加粗、三级仿宋加粗、纯文本序号），支持一键切换「GB/T 9704—2012 严格版」，并正确保留 `10.5pt` 等小数点字号；
- [ ] `frmPaperSetup` 点击“确定”后配置与嵌入字体选项均真实持久化；
- [ ] `WordTransaction.Run(app, name, action)` 在正常与异常分支下均成对关闭 `UndoRecord` 并恢复 `ScreenUpdating = true`。

**Verification:**
- [ ] Tests pass: `dotnet test` / `vstest.console.exe` 运行 `PresetService` 序列化与回退单元测试通过
- [ ] Build succeeds: `msbuild src\公文排版.sln /p:Configuration=Release` 编译零错误
- [ ] Manual check: 在 Word 中修改页面设置点“确定”并重启 Word，参数保持不变；切换预设即时生效

**Dependencies:** None

**Files likely touched:**
- `src/Models/FormatPreset.cs`（新建）
- `src/Services/PresetService.cs`（新建）
- `src/Services/WordTransaction.cs`（新建）
- `src/frmPaperSetup.cs`
- `src/Ribbon1.cs`

**Estimated scope:** Medium (5 files)

---

#### Task 2: 修复红框内正文与 1~4 级标题国标缺陷及全局替换 Bug
**Description:** 重构 `Ribbon1.Fonts.cs`、`Ribbon1.Styles.cs` 与 `Ribbon1.Format.cs`，彻底修复红框审计发现的国标违规和逻辑缺陷：① `SetFont` 分离 `NameFarEast` / `NameAscii` / `NameOther`，并显式赋值 `Bold`/`Italic`（支持清除原加粗/斜体）；② `BtnNormal_Click` 补齐首行缩进 2 字符、两端对齐、段前段后 0 与固定行距（依据当前预设）；③ 三级标题 `"%1．"` 修正为半角 `"%1."`（U+002E）；④ **默认纯文本模式下，1~4 级标题按钮写入带首行缩进 2 字符的纯文本序号（`一、`、`（一）`、`1.`、`（1）`）并同步设置 `OutlineLevel1~4`**，仅在切换至可选 Word 自动编号模式时使用修复后的 `ListTemplate`；UI 标签统一为全角 `标题（一）` / `标题（1）`；⑤ 修正 `HasSelectionOrConfirm()` 混淆“有选区”与“确认全局”导致的全局替换/取消超链接截断 Bug。

**Acceptance criteria:**
- [ ] 点击 `正文` 后中文字体为预设仿宋、西文/数字保持 `Times New Roman`，原加粗/斜体被正确清除，且具备首行缩进 2 字符、两端对齐、固定行距；
- [ ] 默认纯文本模式下写入 `一、`、`（一）`、`1.`（半角 U+002E）、`（1）` 并保留 `OutlineLevel1~4`（导航窗格可见），且默认首行缩进 2 字符（回行顶格）；切换自动编号模式同样无全角点与顶格缺陷；
- [ ] `Ribbon.xml` 标签与实际插入括号一致（全角 `（一）` / `（1）`），并支持扩展为段内标题（仅句号前套标题字体）；
- [ ] 无选区时确认全局执行 `断句重排` / `删除超链接` 均完整作用于全文（而非仅光标之后）。

**Verification:**
- [ ] Tests pass: Unicode 字符校验与范围判定逻辑单元测试通过
- [ ] Build succeeds: `msbuild src\公文排版.sln /p:Configuration=Release` 编译零错误
- [ ] Manual check: 在 Word 新建测试文档，分别测试带加粗/英文数字的段落套用 `正文`、`1~4 级标题`、`段内标题` 及无选区全局 `断句重排`

**Dependencies:** Task 1

**Files likely touched:**
- `src/Ribbon1.Fonts.cs`
- `src/Ribbon1.Styles.cs`
- `src/Ribbon1.Format.cs`
- `src/Ribbon.xml`

**Estimated scope:** Medium (4 files)

---

#### Task 3: 增强红框「字体更改」、缺失字体自检与核心区按钮优化
**Description:** 优化红框右下角 `字体更改` 菜单及 `frmFontChangeDialog.cs`，并清理红框核心区误触风险：① `黑体 => 方正小标宋_GBK` 默认排除三号以下/一级标题段落（或弹窗确认限定为二号/居中主标题），防止误伤一级标题；② 补充 `方正仿宋_GBK`、`方正楷体_GBK` 双向互转预设，替换范围扩展支持可选“正文 + 页眉页脚 + 文本框”，统一纳入 `WordTransaction`；③ 增加常用公文字体本机缺失检测与回退提示；④ 将低频 `着重号` 与非公文元素 `隐藏文字` 移出红框黄金位，收纳至“更多字符格式”子菜单，避免打印漏字误触。

**Acceptance criteria:**
- [ ] 执行 `黑体 => 方正小标宋_GBK` 时默认保护一级标题（`一、` 三号黑体）不被误改；
- [ ] 支持 `仿宋` / `仿宋_GB2312` / `方正仿宋_GBK` 及 `楷体` / `楷体_GB2312` / `方正楷体_GBK` 互转，且可一键撤销；
- [ ] 本机缺失预设公文字体时给出明确缺失列表与替代建议，而非仅报错“非 TrueType 字体”；
- [ ] `隐藏文字` 与 `着重号` 已移出红框主区，保留在二级菜单中可正常调用。

**Verification:**
- [ ] Tests pass: 字体映射表与保护过滤规则单元测试通过
- [ ] Build succeeds: `msbuild src\公文排版.sln /p:Configuration=Release` 编译零错误
- [ ] Manual check: 在含二号黑体主标题与三号黑体一级标题的文档中执行替换，验证仅主标题被替换且支持 `Ctrl+Z` 一步撤销

**Dependencies:** Task 1

**Files likely touched:**
- `src/Ribbon1.Fonts.cs`
- `src/frmFontChangeDialog.cs`
- `src/Ribbon.xml`
- `src/Services/FontCheckService.cs`（新建）

**Estimated scope:** Medium (4 files)

---

### Checkpoint 1: 基础合规稳固（Tasks 1-3 完成后）
- [ ] 解决方案 Release 编译零错误、零新增关键警告
- [ ] 单元测试全部通过
- [ ] 红框内所有默认格式经 Word 实际文档核验符合 GB/T 9704—2012 条款 7.3.3（含回行顶格、半角点、西文字体保护）
- [ ] 人工审阅 UI 调整效果与双预设切换体验后再进入 Phase 2

---

### Phase 2: 一键智能排版引擎

#### Task 4: 公文要素识别与一键全文智能排版引擎
**Description:** 新建 `Services/DocumentParser.cs` 与 `Services/AutoFormatService.cs`，实现纯文本/杂乱草稿到规范公文的一键排版流水线：自动识别发文主标题、主送机关、1~4 级标题（含“句号前加粗/换字体、句号后正文仿宋”的段内标题）、普通正文、附件说明、落款与成文日期；执行空白/空行/半角标点清理 → 页面与网格设置 → 要素样式套用 → 西文数字统一 `Times New Roman`，全流程单步 `UndoRecord` 可撤销。

**Acceptance criteria:**
- [ ] 对包含主标题、主送机关、1~4 级标题、段内句号前标题、正文、附件说明、落款日期的标准样本文档，要素识别准确率 ≥ 95%；
- [ ] 段内标题（如 `1.强化统筹协调。各部门要……`）仅句号及之前套用三级标题格式，句号后自动保持正文仿宋不加粗；
- [ ] 支持一键执行前弹出可勾选预览摘要（识别到各要素数量与清理项），避免黑盒误改；
- [ ] 执行后按一次 `Ctrl+Z` 可完整恢复排版前状态。

**Verification:**
- [ ] Tests pass: 使用 5+ 篇真实公文文本样本测试 `DocumentParser` 识别准确率与边界用例
- [ ] Build succeeds: `msbuild src\公文排版.sln /p:Configuration=Release` 编译零错误
- [ ] Manual check: 粘贴网页/AI 生成的乱格式公文草稿，点击“一键智能排版”并与国标样张逐项比对

**Dependencies:** Task 1, Task 2

**Files likely touched:**
- `src/Services/DocumentParser.cs`（新建）
- `src/Services/AutoFormatService.cs`（新建）
- `src/Ribbon1.Format.cs`
- `src/Ribbon.xml`

**Estimated scope:** Medium (4 files)

---

#### Task 5: 纯文本序号智能顺号与主标题梯形/菱形分行
**Description:** 新建 `Services/NumberingService.cs` 与 `Services/TitleWrapService.cs`：① 围绕默认纯文本序号模式，提供全局/选区智能顺号与重排（增删条目后一键修正 `一、`→`（一）`→`1.`→`（1）` 跳号/重号，支持任意起始号且不限 20）；② 提供主标题智能分行算法（多行按词意完整尽量呈梯形或菱形排列，符合 GB/T 9704—2012 条款 7.3.1），避免“的/关于/通知”孤字折行。

**Acceptance criteria:**
- [ ] 在默认纯文本序号模式下删除“二、”后执行重排，后续“三、”“四、”及下属“（一）”层级计数自动修正，且不破坏正文文本；
- [ ] 主标题超出单行宽度（28 汉字或版心宽度）时，智能分行候选方案不拆断常见词组与“关于……的通知”结构；
- [ ] 预设支持默认「纯文本序号」与可选「Word 自动编号」切换；
- [ ] 两种功能均通过 `WordTransaction` 封装，可一步撤销。

**Verification:**
- [ ] Tests pass: 序号重排状态机与梯形/菱形断行算法单元测试覆盖 1~30 项及孤字场景
- [ ] Build succeeds: `msbuild src\公文排版.sln /p:Configuration=Release` 编译零错误
- [ ] Manual check: 在 Word 中测试超过 25 个条目的重排与 3 行长公文标题的智能分行视觉效果

**Dependencies:** Task 2

**Files likely touched:**
- `src/Services/NumberingService.cs`（新建）
- `src/Services/TitleWrapService.cs`（新建）
- `src/Ribbon1.Fonts.cs`
- `src/Ribbon.xml`

**Estimated scope:** Medium (4 files)

---

### Checkpoint 2: 一键智能排版闭环（Tasks 4-5 完成后）
- [ ] 编译零错误，全部单元测试通过
- [ ] 端到端跑通“导入乱格式草稿 → 一键智能排版 → 主标题智能分行 → 增删条款后一键顺号”完整链路
- [ ] 人工确认排版视觉效果与段内标题规则

---

### Phase 3: 全要素公文模板与表格图片规范

#### Task 6: 可视化单位红头模板库与附件说明生成器
**Description:** 扩展现有 `公文部件.dotx` 单一插入机制，新建 `Services/TemplateLibraryService.cs` 与简洁管理对话框 `frmTemplateLibrary.cs`：支持按“上行文/下行文/平行文/便函/纪要”分类管理单位自定义红头模板（包含份号、密级与保密期限、紧急程度、发文机关标志、发文字号自动六角括号 `〔〕`、签发人、红色分隔线）；新增国标附件说明生成器（自动排版“附件：1. XXXX”，正文下空一行、左空二字、无标点末尾、多附件回行对齐）。

**Acceptance criteria:**
- [ ] 支持导入、预览、编辑元数据并一键套用本机 `%AppData%\KongLongGongWen\templates\` 下的红头模板（不依赖安装目录写权限）；
- [ ] 发文字号自动将半角 `[2026]`、`【2026】` 规范为六角括号 `〔2026〕`，不带虚位（如 `1号` 而非 `01号`）；
- [ ] 附件说明符合 GB/T 9704—2012 条款 7.3.4（左空二字、序号后用半角点、回行与第一行附件名对齐、末尾不加标点）。

**Verification:**
- [ ] Tests pass: 发文字号与附件说明格式化单元测试通过
- [ ] Build succeeds: `msbuild src\公文排版.sln /p:Configuration=Release` 编译零错误
- [ ] Manual check: 套用下行文与上行文模板（含签发人），核对版头红线尺寸与正文上间距符合国标

**Dependencies:** Task 1

**Files likely touched:**
- `src/Services/TemplateLibraryService.cs`（新建）
- `src/frmTemplateLibrary.cs`（新建）
- `src/Ribbon1.Insert.cs`
- `src/Ribbon.xml`

**Estimated scope:** Medium (4 files)

---

#### Task 7: 落款成文日期排版、版记智能沉底与增强页码
**Description:** 新建 `Services/ClosingAndFooterService.cs` 并重构 `Ribbon1.PageNumber.cs`：① 落款与成文日期智能计算（右空四字，署名与日期彼此居中对称，日期自动转换为阿拉伯数字无前导零 `2026年12月21日`，支持单一/联合发文）；② 版记自动沉底（置于末页最下端，双面打印可选自动补空白页使版记落于偶数页，细线/粗线严格按国标磅值）；③ 增强页码支持横页旋转、跳过封面/附件独立编页，并修复 1 页文档或奇偶节设置异常。

**Acceptance criteria:**
- [ ] 单一/联合落款署名与成文日期严格满足国标 7.3.5 右空四字且二者以长者居中对齐；
- [ ] 插入版记可自动将表格/版记段落定位至末页版心最底端，并在勾选“双面打印”时校验是否落在偶数页；
- [ ] 页码为 4 号半角宋体阿拉伯数字 `— 1 —`（一字线与数字间按国标留空），奇偶页外侧对齐准确，横向节页码方向正确或提供竖向页码框选项。

**Verification:**
- [ ] Tests pass: 日期规范化与署名/日期对齐宽度计算单元测试通过
- [ ] Build succeeds: `msbuild src\公文排版.sln /p:Configuration=Release` 编译零错误
- [ ] Manual check: 分别用 1 页、3 页（奇数末页）及含横向表格节的文档实测落款、版记沉底和外侧页码

**Dependencies:** Task 1

**Files likely touched:**
- `src/Services/ClosingAndFooterService.cs`（新建）
- `src/Ribbon1.PageNumber.cs`
- `src/Ribbon1.Insert.cs`
- `src/Ribbon.xml`

**Estimated scope:** Medium (4 files)

---

#### Task 8: 一键公文表格美化与图片规范化
**Description:** 新建 `Services/TableImageService.cs` 并在 Ribbon 增设快捷入口：实现公文高频表格规范操作（清除单元格内首行缩进、按版心 156mm 自动撑满列宽、设置首行“在各页顶端以标题行重复出现”、禁止跨页断行、一键切换「标准公文网格表 / 三线表」、统一表内文字为小四/五号仿宋）；实现文档内所有图片一键清除首行缩进、居中对齐、按版心最大宽度等比缩放并统一嵌入型环绕。

**Acceptance criteria:**
- [ ] 一键美化后表格宽度等于当前节版心宽度（竖页约 156mm），单元格无残留首行缩进，跨页时首行表头自动重复；
- [ ] 支持一键切换「公文网格表」与「三线表」，边框线宽符合出版/公文审美（顶底粗线、内线细线）；
- [ ] 文档内所有超宽图片等比缩至版心以内、取消首行缩进并居中排列，不拉伸变形。

**Verification:**
- [ ] Tests pass: 版心宽度换算与等比缩放计算单元测试通过
- [ ] Build succeeds: `msbuild src\公文排版.sln /p:Configuration=Release` 编译零错误
- [ ] Manual check: 在含合并单元格跨页表、带缩进超宽截图的测试文档上执行美化，验证跨页重复表头及一步撤销

**Dependencies:** Task 1

**Files likely touched:**
- `src/Services/TableImageService.cs`（新建）
- `src/Ribbon1.Shapes.cs`
- `src/Ribbon.xml`

**Estimated scope:** Small (3 files)

---

### Checkpoint 3: 全要素排版闭环（Tasks 6-8 完成后）
- [ ] 编译零错误，全部单元测试通过
- [ ] 在 Microsoft Word 完整演练一篇包含红头、多级标题、跨页表格、插图、附件说明、联合落款、版记沉底、奇偶外侧页码的正式红头文件
- [ ] 核验跨节与横向表格页码及版记沉底位置准确无偏移

---

### Phase 4: 国标体检、脱敏与批量归档

#### Task 9: 公文国标体检与发文前脱敏侧边栏（TaskPane）
**Description:** 新建 `Services/ComplianceAuditService.cs`、`Services/SanitizeService.cs` 和自定义任务窗格 `TaskPanes/AuditTaskPane.cs`：实现交互式公文合规体检（检测缺失字体、1~4 级标题跳级/重号、三级标题全角句点、半角括号/中括号年份、日期前导零、标题末尾误加句号、孤行标题、残留隐藏文字等），支持点击条目定位到原文并“一键修复”；集成发文前脱敏一键清理（删除批注、接受所有修订、清除隐藏文字、擦除作者/修订等文档元数据）。

**Acceptance criteria:**
- [ ] 体检结果按「严重违规 / 建议优化」分级展示，点击任意问题项可准确跳转并高亮对应正文位置；
- [ ] 至少 6 类高频问题（全角句点、年份错括号、日期前导零、标题句号、隐藏文字、标题跳级）支持准确检出，且标点/括号/日期类支持一键修复；
- [ ] 发文前脱敏可一次性清除批注、隐藏文字、文档属性隐私并接受修订（操作前弹出明确二次确认且另存副本优先）。

**Verification:**
- [ ] Tests pass: 体检规则引擎对故意埋入 8 类错误的样本文档检出率 100%、无误报
- [ ] Build succeeds: `msbuild src\公文排版.sln /p:Configuration=Release` 编译零错误
- [ ] Manual check: 在带批注/修订/隐藏文字/错误标点的文档上运行体检、跳转定位、一键修复及脱敏另存

**Dependencies:** Task 1, Task 2, Task 3

**Files likely touched:**
- `src/Services/ComplianceAuditService.cs`（新建）
- `src/Services/SanitizeService.cs`（新建）
- `src/TaskPanes/AuditTaskPane.cs`（新建）
- `src/ThisAddIn.cs`
- `src/Ribbon.xml`

**Estimated scope:** Medium (5 files)

---

#### Task 10: 文件夹级批量处理与智能归档导出（含 OFD 适配）
**Description:** 新建 `Services/BatchProcessService.cs`、`Services/ArchiveExportService.cs` 与对话框 `frmBatchProcess.cs`：支持选择多个文档或整个文件夹，后台执行批量应用国标排版预设、批量字体统一替换、批量转 PDF/DOCX/图片（并预留可选外部工具/驱动的 OFD 导出扩展接口，无环境时友好提示）；支持“按要素智能重命名归档”（自动提取发文字号+主标题+成文日期，支持自定义命名模板如 `{发文字号}_{标题}_{日期}`）及多文档按顺序合并。

**Acceptance criteria:**
- [ ] 可对 10+ 份文档批量执行转 PDF / 字体替换 / 排版，具备实时进度条、中途取消与逐文件成功/失败汇总报告（单文件失败不中断整体任务）；
- [ ] 智能归档可准确清理非法文件名字符，按模板生成可读文件名并在同名时自动追加序号防覆盖；
- [ ] OFD 导出在检测到支持环境时正常输出 `.ofd`，未检测到时明确提示缺少组件而非抛出未捕获异常。

**Verification:**
- [ ] Tests pass: 文件名提取/清洗模板与失败容错逻辑单元测试通过
- [ ] Build succeeds: `msbuild src\公文排版.sln /p:Configuration=Release` 编译零错误
- [ ] Manual check: 准备含 5 份规范/缺损混杂文档的测试文件夹，完成批量排版、批量转 PDF 与智能归档重命名

**Dependencies:** Task 1, Task 4, Task 9

**Files likely touched:**
- `src/Services/BatchProcessService.cs`（新建）
- `src/Services/ArchiveExportService.cs`（新建）
- `src/frmBatchProcess.cs`（新建）
- `src/Ribbon1.Export.cs`
- `src/Ribbon.xml`

**Estimated scope:** Medium (5 files)

---

### Checkpoint 4: 完整发布验收（Tasks 9-10 完成后）
- [ ] 全量编译（Release）与全部单元测试通过
- [ ] 完整跑通 Phase 1~4 核心用户旅程无阻塞、无崩溃
- [ ] 确认 VSTO 安装包/ClickOnce 清单与版本号、更新地址指向私有仓库策略（若需离线/内网分发）
- [ ] 形成更新日志与用户操作速查卡

---

## Risks and Mitigations

| Risk | Impact | Mitigation |
| :--- | :--- | :--- |
| **不同版本 Microsoft Word 行为差异**（2016/2019/2021/365 下 `UndoRecord`、`TaskPanes`、排版网格细节） | Med | 统一在 `WordTransaction` 封装兼容检查与异常回滚；按目标 Word 版本完成 Checkpoint 实机核验。 |
| **目标机器缺失 `仿宋_GB2312` / `方正小标宋简体` 导致静默回退** | High | 在 Task 3 实现字体自检与友好回退映射；导出 PDF 时提示嵌入字体。 |
| **VSTO 加载项升级覆盖 `Properties.Settings` 与安装目录无写权限** | Med | 在 Task 1 立即迁移配置至 `%AppData%\KongLongGongWen\`，模板库亦存放于用户数据目录。 |
| **长文档（50+ 页）批量 COM 调用卡顿** | Med | 关闭 `ScreenUpdating` 与拼写实时检查，优先使用 Range/Find 批量操作而非逐字符遍历，提供进度条与取消机制。 |
| **本地磁盘占用控制** | Low | 采用 `git fetch --depth 1` 浅拉取私有仓库并直接合并至当前工作区，不保留冗余子目录或完整历史。 |

---

## Confirmed Decisions（已确认决策）

1. **默认国标预设取向**：**机关实务版**（二级标题三号楷体加粗、三级标题三号仿宋加粗），同时保留「GB/T 9704—2012 严格版（二/三级不加粗）」一键切换。
2. **标题序号默认模式**：**纯文本序号 + 一键顺号**（跨 Word/WPS/OA 稳定且同步设置 `OutlineLevel1~4`），保留 Word 自动编号作为可选模式。
3. **宿主兼容范围**：**仅适配 Microsoft Word**，不维护 WPS 兼容分支与降级测试。
4. **私有 Fork 现状与拉取方式**：`XeroChina/KongLongGongWen` 目前无自定义提交；通过 `git fetch --depth 1 origin` 浅拉取直接合并至 `d:\Programs\小恐龙公文`（保留 `tasks/`），尽量减少本地磁盘占用。
5. **构建环境**：使用 **GitHub Actions `windows-2022` 云端自动编译打包**（`.github/workflows/build-vsto.yml`），本地零 SDK/VS 磁盘占用；已移除 `src/公文排版.csproj` 中失效的 `FxCopAnalyzers 2.9.2` 包引用与强检查。
6. **签名策略**：采用**条件签名**——若配置 `SIGN_CERT_BASE64`/`SIGN_CERT_PASSWORD` Secrets 或本地存在 `xkonglong.com.pfx` 则使用正式证书；否则自动生成临时自签名测试证书并导出 `.cer` 随产物打包。
