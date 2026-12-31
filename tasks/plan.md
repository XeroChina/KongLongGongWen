# 完整升级规划：小恐龙公文排版助手（KongLongGongWen）

> **文档用途**：供第三方技术审核 → 确认定稿后拆分为 **TRAE** 分批执行提示词 → 本方按验收门禁执行最终验收。  
> **当前状态**：规划已按第三方审核意见完成 **P0（5 项）+ P1（4 项）全量修订（v1.1）**，待最终确认冻结（本轮未修改 `src/` 或 `.github/` 下任何业务代码）。  
> **基线提交**：`origin/main` @ `2953554`（GitHub Actions Run `50750139603` — `success`）。

### v1.1 审核意见修订对照表

| 编号 | 级别 | 修订位置 | 处置摘要 |
| :---: | :---: | :--- | :--- |
| **F1** | P0 | §4.1 | 明确仓库尚无 `scripts/` 目录，改为“在 Task A2 中新建 `scripts/generate_icons.ps1`” |
| **O1** | P0 | §2.2 / Task A1 / Gate 2 | 要求在 `src/公文排版.csproj` 公共 `<PropertyGroup>` 显式添加 `<LangVersion>7.3</LangVersion>` |
| **A1** | P0 | §2.1 / §5 / Task C3 | 锁定**方案 A**：明确定位印章密码锁为防误盖/借用的 UX 门禁，PBKDF2 仅消除配置文件明文口令风险，不做印章原图离线加密 |
| **A2** | P0 | §3.2 / Task A1 | 补全写权限探测**会话级单次缓存**、**删除失败忽略**语义、回落标准模式时的**双配置冲突提示与合并引导** |
| **A3** | P0 | Task C5 / §8 | 明确使用**独立隐藏 Word 实例 + 独立 STA 后台线程**、`Quit()` + `FinalReleaseComObject`、单次批量上限（≤50 份 / 合并 ≤30 份或 ≤300 页）与孤儿进程数校验 |
| **B1** | P1 | Task B1 | 定义最小 5 份样稿验证集及按要素计数准确率公式（平均 ≥95%，单份 ≥90%） |
| **B2** | P1 | §4.2 | Ribbon 映射表澄清“A2 建控件骨架”与“各业务任务接线逻辑”分工 |
| **B3** | P1 | Checkpoint A / B / C | 三个 Checkpoint 均增加 Phase 1 既有功能回归抽测门禁 |
| **B4** | P1 | §6 / §8 | 明确 `Ribbon1.designer.cs` / `.csproj` / `ThisAddIn.cs` / `Resources.resx` 等共享文件严格串行化约定 |

---

## 1. 项目概览与当前基线（Baseline）

- **上游仓库**：`https://github.com/xkonglong/gw`（MIT 开源）
- **私有 Fork**：`https://github.com/XeroChina/KongLongGongWen`（本地浅克隆，`.git` 仅 0.67 MB）
- **技术栈**：`.NET Framework 4.8` + VSTO 4.0（Word 加载项）+ Windows Forms + Office 15 PIA + GitHub Actions（`windows-2022`）
- **已完成基线（Phase 1）**：
  1. **云端 CI 与工程清理**：新建 `.github/workflows/build-vsto.yml`（条件签名：无 Secrets 时自动生成自签名测试证书并导出 `.cer`）与 `.gitignore`；清理失效的 `FxCopAnalyzers 2.9.2` 引用、缺失私有资源（`小恐龙logo.png`、`赞赏码.jpg`、`xkonglong.com.cer`）及依赖本机注册表的 `<COMReference>`，改用 `Microsoft.Vbe.Interop` v15.0.0.0 PIA。
  2. **预设与事务基座**：新建 `Models/FormatPreset.cs`、`Services/PresetService.cs`（默认激活「机关实务版」，保留「GB/T 9704—2012 严格版」与「用户自定义」）和 `Services/WordTransaction.cs`；修复 `frmPaperSetup.BtnOK_Click` 漏存配置与 `FormatFontSize` 取整误差。
  3. **红框国标缺陷修复**：新建 `Services/TitleNumberingHelper.cs` 与 `Services/FontAuditService.cs`；修复西文字体被覆盖、无法清除加粗/斜体、三级标题全角句点 `%1．` → 半角 `.`（U+002E）、标题顶格 → 左空二字（回行顶格）、默认纯文本序号 + 保留 `OutlineLevel1~4`、新增段内标题按钮、二号黑体替换保护三号一级标题、修复 `HasSelectionOrConfirm` 全局替换截断 Bug、将低频着重号/隐藏文字移出核心区。
- **本次全景升级目标**：
  在 Phase 1 基线上，融合 **便携化收口**、**CPAHelper 风格现代 Ribbon 视觉重构** 以及对标 **「公文派」与「CPAHelper」** 的核心功能补齐，形成 **阶段 A / 阶段 B / 阶段 C 共 11 个垂直切片任务 + 3 个 Checkpoint**。

---

## 2. 已锁定技术决策与工程红线（TRAE 必须严格遵守）

### 2.1 已锁定技术决策
| # | 决策项 | 结论 |
| :---: | :--- | :--- |
| 1 | 默认预设 | **机关实务版**（二级三号楷体加粗、三级三号仿宋加粗）；保留「GB/T 9704—2012 严格版（二/三级不加粗）」一键切换 |
| 2 | 标题序号模式 | 默认 **纯文本序号 + 一键顺号**（同步设置 `OutlineLevel1~4` 保导航窗格）；可选切换 Word 自动编号 |
| 3 | 宿主兼容范围 | **仅适配 Microsoft Word**（2016 / 2019 / 2021 / 365），不维护 WPS 兼容分支 |
| 4 | 编译与分发 | **GitHub Actions `windows-2022` 云端自动编译打包** + 条件签名（本地零 VS/SDK 磁盘占用） |
| 5 | 配置便携策略 | **双层便携探测单文件 `presets.json`** + 绿色免管理员 `HKCU` 注册脚本 |
| 6 | UI 视觉风格 | 对标 **CPAHelper**：**7 组严格 3 行网格 + 深灰单色（`#3C4043`）扁平线性图标 + 2~4 字短标签** |
| 7 | 依赖克制原则 | **零重型第三方 UI/工具库**（仅用 .NET Framework 4.8 GAC 与 Office PIA；拒绝公文派 12MB 级 `HZH_Controls.dll` 臃肿依赖） |
| 8 | 印章密码安全与边界 | **方案 A（防误盖/借用 UX 门禁）**：严禁明文存储口令（使用 PBKDF2-SHA256 + 16 字节随机盐哈希仅防 `presets.json` 口令泄露）；**明确声明印章 PNG 原图本身明文存储，本锁不防物理磁盘提取，亦不替代 CA 数字签名** |

### 2.2 TRAE 开发红线（违反即验收不通过）
1. **严格遵守 C# 7.3 语法（并显式锁定）**：本项目为 `.NET Framework 4.8` 非 SDK 风格 `.csproj`，必须在公共 `<PropertyGroup>` 中**显式声明 `<LangVersion>7.3</LangVersion>`**（Task A1 落地），消除本地与 CI 构建环境漂移；**严禁**使用 C# 8+ 语法（禁止：无大括号 `using var`、`string?` 可空引用类型、`switch` 表达式、范围索引 `^1`、目标类型 `new()`、文件范围命名空间）。
2. **实际生效 UI 文件是 `src/Ribbon1.designer.cs`（不是 `src/Ribbon.xml`）**：所有 Ribbon 控件增删改、标签修改、事件绑定必须在 `src/Ribbon1.designer.cs` 中完成，并同步更新 `src/ThisAddIn.cs` 的 `ControlEnable()`。
3. **显式注册新建文件**：非 SDK 风格 `src/公文排版.csproj` 必须为每个新建 `.cs` 添加 `<Compile Include="..." />`，为每个新建图标/资源同步更新 `src/Properties/Resources.resx`、`Resources.Designer.cs` 与 `.csproj`。
4. **统一事务包裹**：所有修改 Word 文档的命令必须通过 `WordTransaction.Run(WordApp, "操作名", delegate { ... })` 执行，确保单步 `Ctrl+Z` 可撤销与异常后恢复 `ScreenUpdating = true`。
5. **严禁提交私钥或临时构建产物**：不得修改 `.gitignore` 放行 `*.pfx` / `*.snk` / `bin/` / `obj/` / `dist/`；不得硬编码任何正式证书指纹。

---

## 3. 便携配置架构与绿色部署方案

### 3.1 现状诊断（为什么目前不便携）
- 核心排版预设（Phase 1）保存在 `%AppData%\KongLongGongWen\presets.json`，升级不丢失，但不随插件目录走。
- 以下遗留配置仍分散在 `.NET Properties.Settings`（`%LocalAppData%\Microsoft_Corporation\...user.config`）：
  - `src/Ribbon1.Vba.cs`：`VBA历史`、`VBA路径`
  - `src/Ribbon1.Export.cs`：`DPI`
  - `src/Ribbon1.cs` / `src/AboutBox1.cs` / `src/frmPaperSetup.cs`：`在线帮助`、`帮助_页面设置`、`帮助_高级功能`

### 3.2 双层便携探测算法（`PresetService` 升级）
1. 获取插件 DLL 所在目录 `dllDir`（通过 `GetDllPath()`）；
2. 若 `File.Exists(dllDir\portable.flag)` **或** `File.Exists(dllDir\presets.json)`：
   - 执行一次目录写权限探测（写入随机名临时文件 `.write_test_<Guid>.tmp` 后尝试删除）；
   - **可写** → 启用 **便携模式**（`IsPortableMode = true`）：配置文件为 `dllDir\presets.json`，默认数据根目录为 `dllDir\UserData\`（下含 `Templates\`、`Seals\`、`Vba\`），保存路径时若位于 `dllDir` 下则存储**相对路径**；
   - **不可写**（例如放在 `Program Files`）→ 静默回落标准模式。
3. 未检测到便携标记 → 启用 **标准模式**（`IsPortableMode = false`）：配置文件为 `%AppData%\KongLongGongWen\presets.json`，数据根目录为 `%AppData%\KongLongGongWen\`。
4. **探测可靠性与用户感知补充规则**：
   - **会话级单次缓存**：仅在 `PresetService` 首次初始化时执行一次探测，结果缓存在只读属性 `IsPortableMode` 中，单次 Word 会话内不重复创建/删除探测文件（避免 I/O 抖动及企业杀软误报拦截）；
   - **删除失败语义**：只要 `.write_test_<Guid>.tmp` 写入成功即判定目录可写；删除失败（如杀软扫描短暂锁文件）仅 `Debug.WriteLine` 记录并忽略，不错误降级；
   - **双配置冲突提示**：回落到标准模式（`%AppData%`）时，若同时检测到插件目录存在只读 `presets.json` 且 `%AppData%` 已有旧配置，置位 `HasDualConfigConflict = true`，并在「全局配置」窗体顶部展示醒目提示（说明当前读取来源并提供一键导入/合并入口）。

### 3.3 `presets.json` Schema v2 字段设计
```json
{
  "SchemaVersion": 2,
  "ActivePresetId": "agency-practice",
  "Presets": [ /* 机关实务版 / GB/T 9704 严格版 / 用户自定义 */ ],
  "AppPreferences": {
    "ExportDpi": 200,
    "VbaFolder": "",
    "VbaHistory": [],
    "TemplateRepoPath": "",
    "DefaultPrintDuplexHint": true,
    "HelpUrls": {
      "OnlineHelp": "https://gw.xkonglong.com",
      "PaperSetupHelp": "https://gw.xkonglong.com",
      "AdvancedHelp": "https://gw.xkonglong.com"
    }
  },
  "UnitProfiles": [
    {
      "Id": "default-unit",
      "OrgName": "XX单位",
      "OrgNameLine2": "",
      "DocCodePrefix": "XX发",
      "DefaultSigner": "",
      "CcTargets": "",
      "PrintOrg": "XX单位办公室",
      "RedLineStyle": "standard",
      "DefaultHeaderFont": "方正小标宋简体",
      "DefaultHeaderSizePt": 36
    }
  ],
  "SealProfiles": [
    {
      "Id": "default-seal",
      "Name": "示例公章",
      "ImagePath": "",
      "WidthMm": 42.0,
      "IsProtected": false,
      "PasswordSalt": "",
      "PasswordHash": ""
    }
  ]
}
```
- **单次静默迁移**：首次读取 Schema v1（或无 `AppPreferences`）时，自动把旧 `Properties.Settings.Default` 中的 `VBA历史`、`VBA路径`、`DPI` 迁移进 `presets.json` 并标记 `SchemaVersion = 2`。
- **导入 / 导出 / 打开目录**：`方案切换▼` 内提供一键「导出配置」「导入配置」「打开配置目录」，显示当前运行模式（便携模式 / 标准模式）。

### 3.4 绿色免管理员注册脚本（参考 `公文派/HiuWord.reg`）
在 GitHub Actions 产物 `dist\` 中随包生成两个脚本（并随包放置空 `portable.flag` 作为可选默认便携开关）：
- **`scripts/一键注册插件.ps1`**（打包进 `dist\`）：
  - 动态获取脚本所在目录的 `公文排版.vsto` 绝对路径（无需硬编码 `D:\Output\...`）；
  - 从 `.vsto` XML 中提取内嵌 RSA `<PublicKey>` 与 `SolutionId` GUID；
  - 写入当前用户 `HKCU`（**无需管理员权限**）：
    - `HKCU\Software\Microsoft\Office\Word\Addins\公文排版`（`LoadBehavior = 3`，`Manifest = file:///<path>|vstolocal`）
    - `HKCU\Software\Microsoft\VSTO\Security\Inclusion\{GUID}`（`Url` + `PublicKey`）
    - `HKCU\Software\Microsoft\VSTO\SolutionMetadata\{GUID}`（`PreferredClr = v4.0.30319`）
  - 检查 Word 进程是否运行，提示重启 Word 生效。
- **`scripts/卸载插件.ps1`**：反向清理上述 `HKCU` 键，不删除用户配置目录（可选询问是否清理）。

---

## 4. CPAHelper 风格 Ribbon UI 重构规范

### 4.1 视觉与排版纪律
- **图标风格**：统一深灰单色（`#3C4043`）扁平线性矢量风格图标，1.75–2px 描边、圆角端点、透明背景 PNG；大按钮 `32×32`，小按钮 `16×16`；**在 Task A2 中新建 `scripts/generate_icons.ps1`**（当前仓库尚无 `scripts/` 目录），基于纯 .NET `System.Drawing` 一次性生成并写入 `src/Resources/`，确保风格 100% 统一。
- **网格纪律**：每组只允许 `1 个大按钮 + N 列严格 3 行对齐的小按钮`（或纯 `2 列 × 3 行`）；**禁止**无文字小图标按钮、**禁止**组内竖线分隔符、**禁止**突兀的宽下拉框；所有按钮标签严格控制在 **2~4 个汉字**（一级/二级/三级/四级允许带极短序数标示）。
- **组序遵循公文写作流水线**：`版面 → 层级与文字 → 公文部件 → 表格与图 → 审校定稿 → 发布导出 → 其他`。

### 4.2 7 大分组完整控件映射表

| 分组 (`Name` / 标签) | 大按钮 | 小按钮网格（每列严格 3 行） | 阶段归属 |
| :--- | :--- | :--- | :--- |
| **版面**<br>`group1` | **`一键排版▼`**<br>`mnuAutoFormat`（B1 接全自动流水线；A2 先建控件占位） | 列 1：<br>• `边距设置▼`（公文37/35/28/26、信函27/20/28/26、默认边距、横/纵向、插横页/竖页、装订线增删、页面设置窗体）<br>• `段落缩进▼`（左空1字、左空2字、右空1字、右空2字、右空4字、段落顶格）<br>• `段落行距▼`（固定28磅、固定28.95磅、固定12磅、单倍/1.2/1.5/2/2.5倍） | A2 建全部控件<br>A3 接边距/缩进/行距逻辑<br>B1 接一键排版大按钮逻辑 |
| **层级与文字**<br>`group3` | **`正文格式`**<br>`btnNormal` | 列 1：`公文主标`、`公文副标`、`段内标题`<br>列 2：`一级 一、▼`、`二级 （一）▼`、`三级 1.▼`<br>列 3：`四级 （1）▼`、`序号顺号`（B2）、`公文样式▼`（样式面板/强制重建/三号黑体/三号楷体/四号仿宋/清除格式） | A2 建控件/接 Phase 1<br>A3 接副标与清除格式<br>B2 接序号顺号逻辑 |
| **公文部件**<br>`group4` | **`红头向导▼`**<br>`btnRedHeaderWizard`（C1 可视化窗体 + 单行/联合/同属快捷项） | 列 1：`公文函线▼`（普通红线/五角星/党发/等宽/上文武/下文武/下沿/清除）、`版记落款▼`（可视化版记/单双行版记/落款对齐/日期含中文大写）、`插入页码▼`（居中/外侧/居右/光标处/横页页码）<br>列 2：`公文符号▼`（常用符号/括号转六角/带圈数字）、`附件说明`（C1）、`电子签章▼`（常用印章/链接/嵌入/印章管理） | A2 建控件/迁移既有项<br>C1 接红头/7函线/附件<br>C2 接版记/落款/增强页码<br>C3 接常用签章管理 |
| **表格与图**<br>`grpTableImage` | **`表格美化▼`**<br>`mnuTableFormat`（B3：网格表/三线表） | 列 1：<br>• `跨页表头`（B3）<br>• `撑满版心`（B3）<br>• `图片居中▼`（B3 图片居中 + 既有选全部表/选全部图/环绕转换） | A2 建控件/迁移既有项<br>B3 接美化/表头/撑满/居中 |
| **审校定稿**<br>`grpReview` | **`格式体检`**<br>`btnAuditPane`（C4 TaskPane） | 列 1：<br>• `清洁定稿▼`（C4 脱敏清理 + A2 收纳着重号/隐藏文字）<br>• `字体更改▼`（国标/方正互转、二号黑体保护、自定义对话框、字体自检）<br>• `清理工具▼`（断句重排、软回车转回车、删空白/空行/分页符/分节符/页眉横线/页脚/图片/表格/图表/超链接/框转文字/英中标点互转） | A2 建控件/迁移既有项<br>A3 接扩展清理工具<br>C4 接体检面板与脱敏 |
| **发布导出**<br>`group6` | **`导出副本▼`**<br>`glyBak`（PDF/DOC/PNG/JPG/当前页存图） | 列 1：`批量转PDF`（C5，含 OFD 扩展适配）、`批量合并`（C5）、`批量拆分▼`（按节/按页/选区另存）<br>列 2：`快捷打印▼`（直接/当页/奇数页/偶数页，A3）、`限制编辑`、`文档加密▼`（设密码/清打开/清修改） | A2 建控件/迁移既有项<br>A3 接快捷打印逻辑<br>C5 接批量工具箱逻辑 |
| **其他**<br>`group5` | **`全局配置`**<br>`btnGlobalConfig`（打开新版预设与字体配置窗体） | 列 1：<br>• `方案切换▼`（机关实务版/GB/T 9704 严格版/序号模式/导出配置/导入配置/打开配置目录）<br>• `模板仓库`（C3）<br>• `脚本关于▼`（VBA 脚本/历史/清理、朗读/设置、关于、在线帮助） | A1/A2 建控件/接配置<br>C3 接模板仓库逻辑 |

> **防重复建设说明**：所有 7 个分组的 Ribbon 控件骨架与图标统一由 **Task A2 一次性建立**；后续 A3/B1~B3/C1~C5 **仅挂载业务逻辑与窗体，不重复重建已有控件**。`group2`（旧孤立“公文标题”宽下拉框）与 `groupTest`（旧“实验室”杂项组）被彻底合并消化，**无任何遗失功能**。`ThisAddIn.ControlEnable()` 同步按文档可编辑状态控制全部写文档按钮（`全局配置`、`方案切换`、`模板仓库`、`导出副本`、`脚本关于` 保持可用）。

---

## 5. 对标「公文派」与「CPAHelper」的功能取舍矩阵

| 类别 | 功能项 | 来源对标 | 处置策略 |
| :--- | :--- | :--- | :--- |
| **完整吸收** | 3 套快捷页边距（公文 37/35/28/26、信函 27/20/28/26、默认） | 公文派 | 纳入 Task A3 |
| **完整吸收** | 页面横/纵向切换、插横页/竖页、左侧/边角装订线增删 | 公文派 | 纳入 Task A3 |
| **完整吸收** | 独立副标题样式（三号楷体）、左空 1/2 字、右空 1/2/4 字、8 档常用行距下拉、一键清除格式 | 公文派 | 纳入 Task A3 |
| **完整吸收** | 扩展清理（分页符/分节符/页眉/页脚/图片/表格/图表/全文框转文字） | 公文派 | 纳入 Task A3 |
| **完整吸收** | 快捷打印（直接打印 / 打印当页 / 奇数页 / 偶数页） | 公文派 | 纳入 Task A3 |
| **完整吸收** | 可视化红头向导（份号、密级★期限、紧急程度、发文字号、签发人、双行机关）+ 7 种函线 | 公文派 | 纳入 Task C1 |
| **完整吸收** | 独立落款右对齐 + 中文大写日期（`二〇二六年十二月三十日`）+ 可视化版记窗体 | 公文派 | 纳入 Task C2 |
| **完整吸收** | 便携模板仓库（绑定目录、存为模板、双击新建文档） | 公文派 | 纳入 Task C3 |
| **完整吸收** | 常用电子签章库 + 独立密码锁（**方案 A：PBKDF2-SHA256 哈希仅防配置明文口令泄露，原图仍为明文，定位为防误盖/借用 UX 门禁**） | 公文派（口令去明文） | 纳入 Task C3 |
| **完整吸收** | 表格美化（跨页重复表头、撑满版心、三线表/网格表）与图片居中 | CPAHelper | 纳入 Task B3 |
| **完整吸收** | 批量转 PDF、批量合并、批量拆分、清洁定稿（脱敏） | CPAHelper | 纳入 Task C4/C5 |
| **优势保持/强化** | 多套国标预设切换（机关实务版 vs GB/T 9704 严格版） | 小恐龙独有 | Phase 1 已实现 |
| **优势保持/强化** | 段内句号前标题 + 纯文本序号智能顺号 + `OutlineLevel1~4` | 小恐龙独有 | Phase 1 + B2 |
| **优势保持/强化** | 二号黑体防误伤一级标题 + 本机公文字体自检 | 小恐龙独有 | Phase 1 已实现 |
| **优势保持/强化** | 公文要素识别 + 一键全文智能排版（带预览） | 易公文/思享 | 纳入 Task B1 |
| **优势保持/强化** | 主标题梯形/菱形智能分行 + 附件说明国标生成器 | GB/T 9704—2012 | 纳入 Task B2/C1 |
| **优势保持/强化** | 公文国标体检侧边栏（分级检出、点击定位、一键修复） | 审校类插件 | 纳入 Task C4 |
| **明确舍弃** | `XPS 发布` | 公文派 | 现代办公已全面被 PDF/OFD 取代，维护价值极低 |
| **明确舍弃** | 重型 `OCR 文字识别` | 公文派 | 体积大、离线准确率有限，非排版核心职责 |
| **明确舍弃** | 12MB 第三方 UI 库 `HZH_Controls.dll` | 公文派 | 体积臃肿、引入 DLL 冲突风险，改用原生 WinForms + 扁平样式 |
| **明确舍弃** | 明文存储印章密码（`Eseal_Key=123456`） | 公文派 | 配置文件明文口令易泄露/撞库，改为加盐 PBKDF2-SHA256（并明确声明为防误盖 UX 门禁） |

---

## 6. 依赖关系图（DAG）

```text
[已完成基线: Phase 1 @ 2953554]
            │
            ▼
   ┌────────────────┐
   │ Task A1:       │  便携 presets.json v2 + 清理 Properties.Settings
   │ 便携配置与脚本 │  + 一键注册/卸载绿色脚本
   └───────┬────────┘
           ├────────────────────────┐
           ▼                        ▼
   ┌────────────────┐       ┌────────────────┐
   │ Task A2:       │       │ Task A3:       │
   │ 扁平单色图标 + │       │ 公文派高频快捷 │
   │ 7组Ribbon重构  │       │ 工具补齐       │
   └───────┬────────┘       └───────┬────────┘
           └───────────┬────────────┘
                       ▼
           [Checkpoint A: 便携 + 视觉 + 高频工具验收]
                       │
        ┌──────────────┼──────────────┐
        ▼              ▼              ▼
┌──────────────┐┌──────────────┐┌──────────────┐
│ Task B1:     ││ Task B2:     ││ Task B3:     │
│ 一键智能排版 ││ 纯文本顺号 + ││ 表格美化 +   │
│ 引擎与预览框 ││ 主标题分行   ││ 图片居中规范 │
└──────┬───────┘└──────┬───────┘└──────┬───────┘
       └───────────────┼───────────────┘
                       ▼
           [Checkpoint B: 智能排版与表格图片验收]
                       │
   ┌──────────┬────────┼────────┬──────────┐
   ▼          ▼        ▼        ▼          ▼
┌──────┐  ┌──────┐ ┌──────┐ ┌──────┐  ┌──────┐
│  C1  │  │  C2  │ │  C3  │ │  C4  │  │  C5  │
│红头与│  │落款版│ │模板与│ │体检与│  │批量与│
│附件  │  │记页码│ │签章库│ │脱敏  │  │归档  │
└──┬───┘  └──┬───┘ └──┬───┘ └──┬───┘  └──┬───┘
   └─────────┴────────┼────────┴─────────┘
                      ▼
          [Checkpoint C: 全要素终验与发布]
```

> **并行与串行化规则（防 TRAE 合并冲突）**：凡触达共享文件 `src/Ribbon1.designer.cs`、`src/公文排版.csproj`、`src/ThisAddIn.cs`、`src/Properties/Resources.resx` 的任务**必须严格串行执行**；仅在 Task A2 骨架与接口契约冻结后，相互独立的 `Services/*.cs` 与独立 WinForms 窗体才允许并行生成，最后由单一合入步骤串行完成 `.csproj` 注册与 Ribbon 接线。

---

## 7. 详细任务拆解（11 个任务 + 3 个 Checkpoint）

### 阶段 A：便携化收口 + CPAHelper 风格 Ribbon 重构 + 高频快捷项

#### Task A1：便携配置引擎（Schema v2）、显式 LangVersion 7.3、清理遗留配置与绿色注册脚本
**Description:** 在 `src/公文排版.csproj` 公共 `<PropertyGroup>` 显式添加 `<LangVersion>7.3</LangVersion>`；升级 `Models/FormatPreset.cs` 与 `Services/PresetService.cs` 至 Schema v2，实现双层便携探测（插件目录含 `portable.flag` 或 `presets.json` 且可写 → 便携模式，否则回落 `%AppData%\KongLongGongWen\`；遵循**单次会话缓存、删除失败忽略、双配置冲突提示**三条规则）。将 `VBA历史`、`VBA路径`、`DPI`、`帮助链接` 彻底迁移出 `Properties.Settings`，新增 `UnitProfiles` / `SealProfiles` 数据结构、单次静默迁移以及配置导入/导出/打开目录方法。同时在 `scripts/` 下编写绿色免管理员 `一键注册插件.ps1` 和 `卸载插件.ps1`，并在 `.github/workflows/build-vsto.yml` 中随包输出。

**Scope & Non-Goals:** 本任务仅处理工程语言版本显式锁定、配置模型、持久化服务、遗留设置迁移与打包脚本，不改 Ribbon 大布局与红头/版记 UI。

**Acceptance criteria:**
- [ ] `src/公文排版.csproj` 已显式声明 `<LangVersion>7.3</LangVersion>`；
- [ ] 插件目录存在 `portable.flag` 且可写时，`presets.json` 读写路径严格落在插件同目录，且相对路径可随目录搬家正常解析；探测结果在单次 Word 会话内缓存、删除临时探测文件失败不误降级；只读目录自动回落 `%AppData%` 并在存在双份配置时置位 `HasDualConfigConflict` 与提示横幅；
- [ ] `src/` 业务 `.cs` 中零处直接读写 `Properties.Settings.Default`（仅迁移方法内保留只读旧值）；
- [ ] 配置损坏时自动备份 `.corrupt.bak` 并恢复默认「机关实务版」；支持 JSON 一键导入/导出；
- [ ] `一键注册插件.ps1` 从当前目录 `公文排版.vsto` 动态读取公钥与 `SolutionId` 并写入 `HKCU`，零管理员权限依赖。

**Verification:**
- [ ] 静态检查：`Properties.Settings.Default` 引用仅出现在 `PresetService.MigrateLegacySettings` 内；XML/C# 7.3 扫描 0 违规；`<LangVersion>7.3</LangVersion>` 存在
- [ ] CI 构建：GitHub Actions `build-vsto.yml` 编译成功且 `dist/` 包含 `一键注册插件.ps1`、`卸载插件.ps1`、`portable.flag`
- [ ] Word 实机：解压产物至 `D:\TestA`，运行 `一键注册插件.ps1` 修改预设后将整文件夹移动至 `D:\TestB` 重新注册，预设完整保留

**Dependencies:** 基线 Phase 1（`2953554`）  
**Files likely touched:** `src/公文排版.csproj`、`src/Models/FormatPreset.cs`、`src/Services/PresetService.cs`、`src/Ribbon1.Vba.cs`、`src/Ribbon1.Export.cs`、`scripts/一键注册插件.ps1`（新建）、`.github/workflows/build-vsto.yml`  
**Estimated scope:** Medium (6-7 files)

---

#### Task A2：CPAHelper 风格深灰单色图标集与 7 组 3 行网格 Ribbon 重构
**Description:** 编写离线图标生成脚本 `scripts/generate_icons.ps1`，生成一套统一深灰（`#3C4043`）扁平单色线性 PNG 图标（`32×32` 大图标与 `16×16` 小图标）并注册入 `src/Resources/`、`Properties/Resources.resx` 与 `Resources.Designer.cs`。严格按本文第 4.2 节蓝图重构 `src/Ribbon1.designer.cs` 为 7 个分组（`版面` / `层级与文字` / `公文部件` / `表格与图` / `审校定稿` / `发布导出` / `其他`），移除旧 `group2` / `groupTest` 杂乱布局与无文字按钮，同步更新 `src/ThisAddIn.cs` 的 `ControlEnable()`。

**Scope & Non-Goals:** 本任务完成视觉与骨架重构；尚未实现的阶段 B/C 按钮先创建控件并设为友好提示（或挂接占位处理器），不在本任务实现复杂业务逻辑。

**Acceptance criteria:**
- [ ] 所有新建/替换图标均为统一 `#3C4043` 透明底线性 PNG（无杂色旧图标混用）；
- [ ] 7 个分组严格遵守 `1 大钮 + 3 行网格` 或 `2×3` 网格，标签均为 2~4 字短文本，无无文字小图标按钮、无宽 ComboBox；
- [ ] `Ribbon1.designer.cs` 所有事件处理器 100% 绑定且无死引用；`ThisAddIn.ControlEnable()` 正确区分读写按钮与常驻按钮；
- [ ] 在 Word 1920×1080（100% 与 125% 缩放）下 7 组完整铺开不重叠、不乱折行。

**Verification:**
- [ ] 静态检查：`公文排版.csproj` / `Resources.resx` XML 良构，所有 `<Compile>` / 资源文件 0 缺失，Ribbon 事件处理器 100% 匹配，C# 7.3 0 违规
- [ ] CI 构建：GitHub Actions Release 编译绿灯
- [ ] Word 实机：截图比对 CPAHelper 风格，确认 7 组齐整美观、无遗漏原有已实现功能

**Dependencies:** Task A1  
**Files likely touched:** `scripts/generate_icons.ps1`（新建）、`src/Resources/*.png`、`src/Properties/Resources.resx`、`src/Properties/Resources.Designer.cs`、`src/Ribbon1.designer.cs`、`src/ThisAddIn.cs`  
**Estimated scope:** Medium (5 files + 图标资源集)

---

#### Task A3：对标公文派高频快捷工具补齐
**Description:** 新建 `Services/QuickToolsService.cs` 并在对应 Ribbon 下拉菜单接线，补齐公文派最实用的日常高频快捷工具：① **3 套快捷页边距**（公文 37/35/28/26mm、信函 27/20/28/26mm、默认 25.4/25.4/31.8/31.8mm）+ 横/纵向切换 + 插横页/竖页 + 左侧装订线插入/删除；② **副标题样式**（三号楷体，支持居中或右对齐）+ **缩进下拉**（左空 1/2 字、右空 1/2/4 字、段落顶格）+ **行距下拉**（固定 28 磅、28.95 磅、12 磅、单倍/1.2/1.5/2/2.5 倍）+ **一键清除格式**；③ **扩展清理工具**（删除分页符/分节符/页眉/页脚/全部图片/全部表格/全部图表、全文文本框转文字）；④ **快捷打印**（直接打印、打印当前页、仅奇数页、仅偶数页）。

**Scope & Non-Goals:** 不包含可视化红头向导、模板仓库、自动要素识别与批量工具箱。

**Acceptance criteria:**
- [ ] 3 套边距、横/纵向、装订线增删、缩进 6 档、行距 8 档与副标题样式均通过 `WordTransaction` 执行且一步 `Ctrl+Z` 可撤销；
- [ ] 扩展清理各项支持“有选区作用选区、无选区弹窗确认全文”（删除表格/图片/分节符等危险操作具备二次确认）；
- [ ] `打印奇数页` / `打印偶数页` 正确调用 Word `PrintOut(Pages: ..., PageType: ...)`，满足双面印公文需求；
- [ ] `清理全文文本框` 可遍历主文档 `Shapes` 将所有含文本的文本框转为普通段落并保持顺序。

**Verification:**
- [ ] 静态检查：C# 7.3 0 违规，所有危险操作含确认提示与 `WordTransaction`
- [ ] CI 构建：GitHub Actions Release 编译绿灯
- [ ] Word 实机：逐项验证公文/信函边距切换、右空 4 字、28.95 磅行距、删分页符/分节符、全文文本框转文字

**Dependencies:** Task A1, Task A2  
**Files likely touched:** `src/Services/QuickToolsService.cs`（新建）、`src/Ribbon1.Layout.cs`、`src/Ribbon1.Format.cs`、`src/Ribbon1.Fonts.cs`、`src/Ribbon1.designer.cs`、`src/公文排版.csproj`  
**Estimated scope:** Medium (6 files)

---

#### Checkpoint A：阶段 A 验收
- [ ] 便携搬家测试通过（`presets.json` 零残留于系统目录，双配置冲突提示逻辑验证通过）
- [ ] 绿色免管理员 `一键注册插件.ps1` 在干净路径运行成功
- [ ] CPAHelper 风格 7 组 3 行网格 UI 视觉验收通过
- [ ] **Phase 1 既有功能回归抽测通过**（机关实务版/GB/T 9704 严格版切换、西文 `Times New Roman` 保护、三级半角 `.`、段内标题、二号黑体保护一级标题、字体自检、全局替换）
- [ ] 阶段 A 全部高频工具在 Word 实机测试通过且 CI 绿灯

---

### 阶段 B：一键智能排版 + 纯文本顺号 + 表格图片规范化

#### Task B1：公文要素识别引擎与一键全文智能排版（带预览）
**Description:** 新建 `Services/DocumentParser.cs`、`Services/AutoFormatService.cs` 与轻量预览对话框 `frmAutoFormatPreview.cs`。实现从乱格式草稿到规范公文的一键排版流水线：自动识别主标题、副标题、主送机关、1~4 级标题（含“句号及之前套标题格式、句号后正文仿宋”的段内标题）、普通正文、附件说明、落款与成文日期；执行前弹出可勾选预览（显示识别数量与拟清理项），执行时按「清理空白/空行/半角标点 → 页面与网格设置 → 要素样式套用 → 西文/数字统一 `Times New Roman`」单步 `WordTransaction` 完成。

**Scope & Non-Goals:** 不自动生成红头或版记；不覆盖用户取消勾选的清理项。

**Acceptance criteria:**
- [ ] 在最小 5 份标准样稿验证集（网页粘贴、AI 生成、1~4 级嵌套含段内标题、多附件+联合落款、含空行/半角标点/软回车旧稿）上，**按要素计数**（`正确识别要素数 / 人工标注总要素数`）**平均识别准确率 ≥ 95% 且任意单份 ≥ 90%**；
- [ ] 段内标题（如 `1.强化责任落实。各部门要……`）仅句号及之前套三级标题样式，句号后保持正文仿宋不加粗；
- [ ] 预览窗体支持取消/勾选“清理空行”“英标转中标”“应用页面设置”“统一西文字体”；
- [ ] 全流程一次 `Ctrl+Z` 完整回滚。

**Verification:**
- [ ] 静态检查：C# 7.3 0 违规，无逐字符慢循环
- [ ] CI 构建：GitHub Actions Release 编译绿灯
- [ ] Word 实机：粘贴网页/AI 生成的乱格式 2~3 页公文样稿，一键排版后逐项核对字号、缩进、行距、西文字体

**Dependencies:** Checkpoint A  
**Files likely touched:** `src/Services/DocumentParser.cs`（新建）、`src/Services/AutoFormatService.cs`（新建）、`src/frmAutoFormatPreview.cs`（新建）、`src/frmAutoFormatPreview.Designer.cs`（新建）、`src/Ribbon1.Format.cs`、`src/公文排版.csproj`  
**Estimated scope:** Medium (6 files)

---

#### Task B2：纯文本序号智能顺号与主标题梯形/菱形智能分行
**Description:** 新建 `Services/NumberingService.cs` 与 `Services/TitleWrapService.cs`：① 针对默认纯文本序号模式，提供选区/全文自动重排（删除或插入任意条目后，一键修复 `一、` → `（一）` → `1.` → `（1）` 的跳号与重号，支持任意数量不限 20，遇到上级标题自动重置下级计数）；② 提供主标题智能分行（多行按词意完整尽量呈梯形或菱形排列，避免“的/关于/通知”孤字折行，符合 GB/T 9704—2012 条款 7.3.1）。

**Scope & Non-Goals:** 不自动修改正文句内出现的中文数字或年份；仅重排段落起始处的结构层次序数。

**Acceptance criteria:**
- [ ] 删除“二、”后执行顺号，后续“三、”“四、”及下属层级自动重排，支持 ≥ 30 个条目且三级点号保持半角 `.`（U+002E）；
- [ ] 仅对纯文本序号段落重排，保留 `OutlineLevel1~4` 与既有段内标题样式不丢失；
- [ ] 超过单行宽度的公文主标题可生成合理梯形/菱形断行（使用软回车 `^l` 保留单段语义，避免拆断“关于……的通知”）；
- [ ] 单步 `WordTransaction` 可撤销。

**Verification:**
- [ ] 静态检查：正则边界安全、C# 7.3 0 违规
- [ ] CI 构建：GitHub Actions Release 编译绿灯
- [ ] Word 实机：测试 25 条以上嵌套标题增删顺号及 32~48 字长标题智能分行效果

**Dependencies:** Checkpoint A  
**Files likely touched:** `src/Services/NumberingService.cs`（新建）、`src/Services/TitleWrapService.cs`（新建）、`src/Ribbon1.Fonts.cs`、`src/Ribbon1.designer.cs`、`src/公文排版.csproj`  
**Estimated scope:** Small (5 files)

---

#### Task B3：一键公文表格美化与图片去缩进等比居中
**Description:** 新建 `Services/TableImageService.cs`，对接 `表格与图` 分组的 `表格美化▼`、`跨页表头`、`撑满版心` 与 `图片居中`：① 表格美化支持「标准公文网格表」与「三线表」两种风格（清除单元格内首行缩进、水平/垂直对齐规范化、表内文字统一小四/五号仿宋可选、顶底粗线/内线细线、禁止跨页断行）；② `跨页表头` 一键设置首行 `HeadingFormat = -1`；③ `撑满版心` 自动按当前节可用版心宽（竖页 ≈156mm）自适应调整列宽；④ `图片居中` 一键清除文档/选区图片首行缩进、居中、设嵌入型并按版心最大宽度等比缩放。

**Scope & Non-Goals:** 不做复杂财务数字千分位/求和计算（避免偏离公文场景）。

**Acceptance criteria:**
- [ ] 美化后表格无残留首行缩进、不跨页撕裂单行、首行跨页自动重复；
- [ ] 「三线表」顶线 1.5pt、表头下线 0.75pt、底线 1.5pt、无竖线；「网格表」外框 1pt、内线 0.5pt；
- [ ] `撑满版心` 兼容竖页与横向节，宽度误差 ≤ 1pt；
- [ ] 所有超宽图片等比缩放至版心以内、不拉伸变形、去缩进居中。

**Verification:**
- [ ] 静态检查：C# 7.3 0 违规、处理合并单元格异常兜底
- [ ] CI 构建：GitHub Actions Release 编译绿灯
- [ ] Word 实机：在含合并单元格跨页表、带缩进超宽截图的文档上实测并验证一步撤销

**Dependencies:** Checkpoint A  
**Files likely touched:** `src/Services/TableImageService.cs`（新建）、`src/Ribbon1.Shapes.cs`、`src/Ribbon1.designer.cs`、`src/公文排版.csproj`  
**Estimated scope:** Small (4 files)

---

#### Checkpoint B：阶段 B 验收
- [ ] 端到端跑通“乱格式草稿 → 一键智能排版 → 主标题梯形分行 → 增删顺号 → 表格三线/网格美化 → 图片居中”
- [ ] **Phase 1 既有功能回归抽测通过**（机关实务版/GB/T 9704 严格版切换、西文 `Times New Roman` 保护、三级半角 `.`、段内标题、二号黑体保护一级标题、字体自检）
- [ ] GitHub Actions Release 编译绿灯，Word 实机无报错

---

### 阶段 C：红头/版记/模板/签章 + 体检脱敏 + 批量归档

#### Task C1：可视化红头向导、7 种公文函线与国标附件说明生成器
**Description:** 新建 `Services/RedHeaderService.cs` 与 `frmRedHeaderWizard.cs`（支持读取/保存 `UnitProfiles`）：通过表单一键生成标准上行文/下行文/平行文/便函版头（份号 6 位、密级★期限、紧急程度、单行/联合/同属发文机关标志、发文字号自动六角括号 `〔〕` 去虚位、签发人 3 号仿宋+楷体）；内置 7 种公文函线（普通红线 2.25pt、五角星函线、党发函线、等宽函线、上文武线、下文武线、下沿函线）及清除函线；新增国标附件说明生成器（正文下空一行、左空二字、`附件：1. XXXX`、多附件回行对齐、末尾无标点）。

**Scope & Non-Goals:** 不强依赖外部设计软件或复杂矢量编辑器；图形线条全部基于 Word 原生 Shape/Paragraph Border 实现。

**Acceptance criteria:**
- [ ] 发文字号自动将 `[2026]`、`【2026】` 规范为六角括号 `〔2026〕`，不出现 `01号` 虚位；
- [ ] 常用单位预设可增删改并写入 `presets.json` 的 `UnitProfiles`（随便携目录带走）；
- [ ] 7 种函线尺寸与红色（`RGB(255,0,0)`）对齐当前版心宽度 156mm；
- [ ] 附件说明严格符合 GB/T 9704—2012 条款 7.3.4。

**Verification:**
- [ ] 静态检查：C# 7.3 0 违规
- [ ] CI 构建：GitHub Actions Release 编译绿灯
- [ ] Word 实机：分别生成上行文（含签发人）与联合下行文红头及 2 项长名附件说明，核对版式

**Dependencies:** Checkpoint B  
**Files likely touched:** `src/Services/RedHeaderService.cs`（新建）、`src/frmRedHeaderWizard.cs`（新建）、`src/frmRedHeaderWizard.Designer.cs`（新建）、`src/Ribbon1.Insert.cs`、`src/公文排版.csproj`  
**Estimated scope:** Medium (5 files)

---

#### Task C2：落款成文日期（含中文大写日期）、可视化版记沉底与增强页码
**Description:** 新建 `Services/ClosingAndFooterService.cs` 与 `frmBanjiWizard.cs`，并升级 `Ribbon1.PageNumber.cs`：① 落款与成文日期智能计算（右空四字、署名与日期以长者居中对齐、日期支持标准阿拉伯 `2026年12月30日` 与**中文大写 `二〇二六年十二月三十日`**、支持单一/联合发文）；② 可视化版记窗体（选常用抄送/印发机关、日期选择器、单行/双行版记），自动将版记沉底至末页底端，勾选“双面打印”时校验末页页码若为奇数自动补空白页；③ 增强页码支持横页页码方向处理与跳过封面/附件独立编页。

**Scope & Non-Goals:** 不修改既有正文排版样式。

**Acceptance criteria:**
- [ ] 署名与日期右空四字且相互居中对称；中文大写日期正确使用 `〇`（U+3007）而非 `零` 或 `0`；
- [ ] 版记表格顶/底粗线 0.35mm（1pt）、内线细线 0.25mm（0.75pt），双面打印模式准确落于偶数页末；
- [ ] 页码为 4 号半角宋体 `— 1 —`，奇偶页外侧对齐准确，横页节页码位置正常。

**Verification:**
- [ ] 静态检查：C# 7.3 0 违规
- [ ] CI 构建：GitHub Actions Release 编译绿灯
- [ ] Word 实机：实测 1 页、3 页（奇数末页补空白页落第 4 页）与含横向表格节的文档

**Dependencies:** Checkpoint B  
**Files likely touched:** `src/Services/ClosingAndFooterService.cs`（新建）、`src/frmBanjiWizard.cs`（新建）、`src/frmBanjiWizard.Designer.cs`（新建）、`src/Ribbon1.PageNumber.cs`、`src/Ribbon1.Insert.cs`、`src/公文排版.csproj`  
**Estimated scope:** Medium (6 files)

---

#### Task C3：便携公文模板仓库与常用电子签章管理（方案 A：防误盖口令门禁）
**Description:** 新建 `Services/TemplateRepoService.cs`、`frmTemplateRepo.cs`、`Services/SealManagerService.cs`、`frmSealManager.cs`：① 模板仓库支持绑定本地文件夹（便携模式下默认 `UserData\Templates\`，存相对路径），列表展示、双击基于模板新建文档、一键把当前文档存为模板；② 电子签章库支持管理常用印章（存 `SealProfiles`），可选启用独立使用密码保护（**明确采用方案 A**：定位为防误操作/防同事临时借用的 UX 门禁），口令采用 **PBKDF2-SHA256（`Rfc2898DeriveBytes`）+ 16 字节随机盐** 存储哈希以消除配置文件明文口令；支持按预设宽度（如 42mm）浮于文字上方插入。

**Scope & Non-Goals:** 不做印章 PNG 原图离线加密防物理提取，不做 CA 数字签名加密；仅做本地印章图片管理与防误盖 UX 口令锁。

**Acceptance criteria:**
- [ ] `presets.json` 中绝不包含明文印章口令（仅有 Base64 盐值与哈希），PBKDF2 校验逻辑准确（输错拦截、输对插入）；
- [ ] 印章管理窗体 UI 显式说明安全边界：“此密码锁仅用于防误盖与防临时借用，印章图片仍为明文存储，不防物理拷贝原图”；
- [ ] 便携模式下模板与印章使用相对路径，整目录搬家后仍可直接打开与插入；
- [ ] 模板“新建公文”通过 `Documents.Add(templatePath)` 创建副本，绝不直接覆写原模板文件。

**Verification:**
- [ ] 静态检查：安全扫描无明文密码字段、C# 7.3 0 违规
- [ ] CI 构建：GitHub Actions Release 编译绿灯
- [ ] Word 实机：存为模板 → 新建文档 → 设置印章密码 → 输错拦截/输对插入 42mm 公章

**Dependencies:** Checkpoint B  
**Files likely touched:** `src/Services/TemplateRepoService.cs`（新建）、`src/frmTemplateRepo.cs`（新建）、`src/Services/SealManagerService.cs`（新建）、`src/frmSealManager.cs`（新建）、`src/公文排版.csproj`  
**Estimated scope:** Medium (5 files)

---

#### Task C4：公文国标合规体检与清洁定稿脱敏侧边栏（TaskPane）
**Description:** 新建 `Services/ComplianceAuditService.cs`、`Services/SanitizeService.cs` 与自定义任务窗格 `TaskPanes/AuditTaskPane.cs`：① 体检至少覆盖 8 类高频问题（缺失字体、三级全角句点、年份错括号 `[2026]`/`【2026】`、日期前导零、标题末尾误加句号、标题跳级/重号、孤行标题、残留隐藏文字），分级展示（严重违规/建议优化），点击条目精确定位高亮原文，标点/括号/日期类支持一键修复；② 清洁定稿脱敏支持一键删除全部批注、接受全部修订并关闭修订追踪、清除隐藏文字、擦除作者/单位/修订者等文档元数据（提供“另存脱敏副本”默认选项）。

**Scope & Non-Goals:** 不接入外部云端 AI 敏感词接口（保持完全离线隐私安全）。

**Acceptance criteria:**
- [ ] 故意埋入 8 类错误的样本文档体检检出率 100%，点击定位误差 0 段；
- [ ] 标点/括号/日期/全角句点/隐藏文字类支持一键修复且可一步撤销；
- [ ] 清洁定稿后导出的脱敏副本无批注、无修订痕迹、无隐藏文字、无个人作者元数据。

**Verification:**
- [ ] 静态检查：C# 7.3 0 违规
- [ ] CI 构建：GitHub Actions Release 编译绿灯
- [ ] Word 实机：使用含批注、修订、隐藏文字、作者属性的错误样本文档完整实测体检→定位→修复→脱敏另存

**Dependencies:** Checkpoint B  
**Files likely touched:** `src/Services/ComplianceAuditService.cs`（新建）、`src/Services/SanitizeService.cs`（新建）、`src/TaskPanes/AuditTaskPane.cs`（新建）、`src/TaskPanes/AuditTaskPane.Designer.cs`（新建）、`src/ThisAddIn.cs`、`src/公文排版.csproj`  
**Estimated scope:** Medium (6 files)

---

#### Task C5：文件夹级批量工具箱与智能归档导出（含 OFD 扩展适配）
**Description:** 新建 `Services/BatchProcessService.cs` 与 `frmBatchProcess.cs`：支持选择多文件或整个文件夹，使用**独立隐藏 Word 实例 + 独立 STA 后台线程**逐一执行：① **批量应用国标排版预设 / 字体统一替换**；② **批量转 PDF**（并预留 `IOfdExporter` 可选外部工具/驱动扩展接口，未检测到 OFD 组件时友好提示）；③ **批量合并文档**（按列表顺序通过分节符拼接保留各篇版式，每 5 份调用 `UndoClear()` 控内存）；④ **批量拆分**（按分节符/分页符/每页拆分）；⑤ **按要素智能重命名归档**（自动提取 `{发文字号}_{标题}_{日期}` 并清洗非法字符，同名自动追加 `_2`）。

**Scope & Non-Goals:** 不内置体积庞大的第三方 PDF/OFD 渲染引擎，PDF 直接走 Word 原生 `ExportAsFixedFormat`；严禁复用用户当前正在编辑的 `WordApp` 实例执行批处理。

**Acceptance criteria:**
- [ ] 批量操作全程在**独立 STA 后台线程**创建的隐藏实例（`new MSWord.Application { Visible = false, DisplayAlerts = wdAlertsNone, ScreenUpdating = false }`）中运行，通过 `Control.BeginInvoke` 更新进度条与支持 `CancellationToken` 取消；不干扰用户当前编辑文档、不阻塞 UI 线程；
- [ ] 给出单次批量上限提示（默认建议单次 ≤50 份文档；批量合并 ≤30 份或累计 ≤300 页），超限弹出确认提示；单文件损坏不中断其余任务；
- [ ] 无论正常结束还是中途取消/异常，`finally` 均执行文档关闭、`app.Quit(false)` 与 `Marshal.FinalReleaseComObject`，任务管理器 `WINWORD.EXE` 进程数恢复至批处理前水平（0 孤儿进程）；
- [ ] 智能归档自动剔除 `\ / : * ? " < > |` 等非法文件名字符并防覆盖；无 OFD 外部组件时友好提示不崩溃。

**Verification:**
- [ ] 静态检查：C# 7.3 0 违规、独立 STA 线程创建与 COM 释放路径完备
- [ ] CI 构建：GitHub Actions Release 编译绿灯
- [ ] Word 实机：记录批处理前 `WINWORD.EXE` 数量，准备含 5 份正常/异常混杂文档的测试目录验证批量转 PDF、合并、拆分、中途取消及智能重命名，确认结束后进程数复原

**Dependencies:** Task B1, Task C4  
**Files likely touched:** `src/Services/BatchProcessService.cs`（新建）、`src/frmBatchProcess.cs`（新建）、`src/frmBatchProcess.Designer.cs`（新建）、`src/Ribbon1.Export.cs`、`src/公文排版.csproj`  
**Estimated scope:** Medium (5 files)

---

#### Checkpoint C：全要素终验与发布
- [ ] 完整演练一篇包含「红头 → 主标题梯形分行 → 多级标题与段内标题 → 跨页三线表 → 插图 → 附件说明 → 联合落款与大写日期 → 版记沉底偶数页 → 奇偶外侧页码 → 合规体检 → 清洁定稿 → 导出 PDF」的全链路正式公文
- [ ] **Phase 1 既有功能回归抽测通过**（含双预设切换、西文保护、三级半角 `.`、二号黑体保护、字体自检与全局替换）
- [ ] GitHub Actions Release 绿灯零新增 Error，产物含 `一键注册插件.ps1`、`卸载插件.ps1`、`portable.flag`、`.cer` 与 `.vsto`
- [ ] 更新 README 与版本更新日志

---

## 8. 风险与缓解矩阵

| 风险 | 影响 | 缓解策略 |
| :--- | :---: | :--- |
| TRAE 生成 C# 8+ 语法导致 `.NET 4.8` 编译失败 | High | 在 TRAE 提示词顶部显式列出 C# 7.3 禁用语法清单，验收时自动执行正则静态门禁 + CI 编译校验 |
| `Ribbon1.designer.cs` 控件名/事件名错配 | High | 验收时运行 PowerShell 脚本校验 100% 事件绑定、XML 良构与 `ThisAddIn.ControlEnable()` 覆盖 |
| 高 DPI（125%/150%/200%）下图标模糊或按钮换行 | Med | 提供清晰 `16×16`/`32×32` 矢量绘制 PNG，并在 100% 与 125% 缩放下实机截屏检查 |
| 插件置于只读目录导致便携写失败 | Med | `PresetService` 实现写入探测与无感回落 `%AppData%\KongLongGongWen\` |
| 长文档/批量处理 COM 卡顿或句柄泄漏 | Med | 统一走 `WordTransaction` 关闭 `ScreenUpdating`，批量流程 `try/finally` 释放文档对象 |
| 企业组策略限制 `HKCU\...\VSTO\Security\Inclusion` | Low | 保留常规 `.cer` + `.vsto` 双击安装路径作为备用兜底 |
| **TRAE 并行修改共享文件冲突**（`Ribbon1.designer.cs` / `.csproj` / `ThisAddIn.cs` / `Resources.resx`） | High | 凡触达上述共享文件的任务**强制串行派发**；仅独立 `Services/*.cs` 与独立窗体可在 A2 冻结后并行，最后单次合入接线 |
| **批量操作 COM 跨线程违规 / 孤儿 `WINWORD.EXE` 进程** | High | Task C5 强制独立 STA 后台线程 + 独立隐藏 Word 实例 + `finally` `Quit()` / `FinalReleaseComObject`，验收核对进程数复原 |
| 印章口令泄露风险与安全预期偏差 | High | 明确采用方案 A（UX 防误盖门禁），严禁明文存储口令（PBKDF2-SHA256 + 随机盐），并在 UI 显式说明原图为明文、不防物理提取 |

---

## 9. 第三方审核要点与 TRAE 协作流程

### 9.1 推荐协作闭环
1. **第三方审核**（当前步骤）：重点审阅第 2 节技术红线、第 3 节便携与安全设计、第 4 节 7 组 Ribbon 布局及第 7 节任务拆解边界是否合理；
2. **定稿**：吸收第三方意见微调本文件；
3. **分批生成 TRAE 提示词**：按 `阶段 A（A1 → A2 → A3） → 阶段 B（B1~B3） → 阶段 C（C1~C5）` 分批输出精确可复制的 TRAE 执行提示词（每批明确列出必改文件、接口契约与禁止事项）；
4. **最终验收**：每批 TRAE 完成后，由本方执行以下 **6 条硬性验收 Gate**：
   - **Gate 1**：`公文排版.csproj` / `Resources.resx` XML 良构，新增 `.cs` 与资源 0 缺失；
   - **Gate 2**：`src/公文排版.csproj` 显式 `<LangVersion>7.3</LangVersion>`，C# 7.3 语法静态扫描 0 违规，`Properties.Settings.Default` 0 残留业务读写；
   - **Gate 3**：`Ribbon1.designer.cs` 全部事件处理器 100% 匹配，无死绑定、无重复 ID；
   - **Gate 4**：GitHub Actions `windows-2022` Release 编译绿灯、0 Error；
   - **Gate 5**：便携目录搬家实测 + `一键注册插件.ps1` 免管理员实测通过；
   - **Gate 6**：Microsoft Word 实机样张逐条对标 GB/T 9704—2012 与「机关实务版」预设通过。
