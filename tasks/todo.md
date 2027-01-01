# Task Checklist: 小恐龙公文排版助手（KongLongGongWen）升级计划

> 完整架构、便携方案、CPAHelper 风格 Ribbon 蓝图、对标公文派取舍矩阵与验收标准见 [plan.md](./plan.md)。  
> **当前状态**：v1.1（已吸收第三方审核全部 5 项 P0 + 4 项 P1 意见），待最终确认冻结 → 生成分批 TRAE 提示词 → 最终由本方验收。

## 已确认决策
- [x] 默认预设：**机关实务版**（二级楷体加粗、三级仿宋加粗；保留「GB/T 9704—2012 严格版」一键切换）
- [x] 标题序号默认模式：**纯文本序号 + 一键顺号**（同步设置 `OutlineLevel1~4`；保留 Word 自动编号可选模式）
- [x] 宿主兼容范围：**仅适配 Microsoft Word**（2016/2019/2021/365）
- [x] 构建与签名：**GitHub Actions `windows-2022` 云端自动编译打包 + 条件签名**（本地零 SDK/VS 占用）
- [x] 配置便携化：**双层便携探测单文件 `presets.json` + 绿色免管理员 `HKCU` 注册脚本**
- [x] UI 视觉风格：对标 **CPAHelper**（7 组严格 3 行网格 + 深灰单色扁平线性图标 `#3C4043` + 2~4 字短标签）
- [x] 依赖克制：零重型第三方 UI/工具库（拒绝 `HZH_Controls.dll`、`XPS`、`OCR`）
- [x] 安全红线（方案 A）：印章密码锁定位为**防误盖/借用 UX 门禁**（UI 显式说明原图明文存储、不防物理提取）；口令严禁明文落盘，采用 PBKDF2-SHA256 + 随机盐哈希
- [x] 编译一致性：Task A1 在 `src/公文排版.csproj` 显式声明 `<LangVersion>7.3</LangVersion>`

---

## 已完成基线：Phase 1（`origin/main` @ `2953554`）
- [x] CI 基座：`.github/workflows/build-vsto.yml`、`.gitignore`、条件签名、清理失效分析器与缺失私有资源、改为 Office 15 PIA
- [x] Task 1：`FormatPreset.cs`、`PresetService.cs`、`WordTransaction.cs`、修复 `frmPaperSetup.BtnOK_Click` 漏存与 `FormatFontSize` 取整
- [x] Task 2：修复红框正文与 1~4 级标题国标缺陷（西文字体保护、清除加粗/斜体、三级半角 `.`、左空二字、纯文本序号、段内标题）及全局替换 Bug
- [x] Task 3：二号及以上黑体保护一级标题、方正仿宋/楷体 GBK 互转、`FontAuditService` 字体自检、移除核心区误触项
- [x] GitHub Actions Run `50750139603` 编译打包通过（`success`）

---

## 阶段 A：便携化收口 + CPAHelper 风格 Ribbon 重构 + 公文派高频工具（待审核 → TRAE）
- [x] **Task A1**：`csproj` 显式 `<LangVersion>7.3</LangVersion>`、便携配置引擎（Schema v2 + 会话级探测缓存 + 删除失败忽略 + 双配置冲突提示）、清理 `Properties.Settings` 残留（`VBA历史`/`VBA路径`/`DPI`）、导入导出配置、绿色免管理员 `一键注册插件.ps1` / `卸载插件.ps1`
- [x] **Task A2**：新建 `scripts/generate_icons.ps1` 生成 CPAHelper 风格 `#3C4043` 扁平单色图标集 + 7 组严格 3 行网格 Ribbon 重构（`Ribbon1.designer.cs`、`Resources.resx`、`ThisAddIn.cs`）
- [x] **Task A3**：补齐公文派高频快捷工具（公文/信函/默认边距、横/纵向与插竖页、装订线增删、副标题样式、左/右空缩进下拉、常用行距下拉、扩展清理、奇偶页快捷打印）

### Checkpoint A
- [ ] 静态门禁全过（XML / `<LangVersion>7.3</LangVersion>` / C# 7.3 / Ribbon 事件 100% 匹配 / `Properties.Settings` 零业务残留）
- [ ] GitHub Actions Release 绿灯，产物含绿色注册脚本与 `portable.flag`
- [ ] **Phase 1 既有功能回归抽测通过**（双预设切换、西文保护、三级半角 `.`、段内标题、二号黑体保护、字体自检、全局替换）
- [ ] Word 实机验收便携搬家 + 7 组布局颜值 + 高频工具功能

---

## 阶段 B：一键智能排版 + 纯文本顺号 + 表格图片规范化（待审核 → TRAE）
- [x] **Task B1**：公文要素识别引擎与一键全文智能排版（带可勾选预览框、段内句号前标题、单步撤销；5 份样稿按要素平均 ≥95% / 单份 ≥90%）
- [x] **Task B2**：纯文本序号全局/选区智能顺号（不限 20、防跳号重号）与主标题梯形/菱形智能分行
- [x] **Task B3**：一键公文表格美化（清缩进、撑满版心、跨页重复表头、禁断行、网格/三线表）与图片去缩进等比居中

### Checkpoint B
- [ ] GitHub Actions Release 绿灯，静态门禁全过
- [ ] **Phase 1 既有功能回归抽测通过**
- [ ] Word 实机端到端跑通“乱格式草稿 → 一键排版 → 分行 → 顺号 → 表格/图片美化”

---

## 阶段 C：红头/版记/模板/签章 + 体检脱敏 + 批量归档（待审核 → TRAE）
- [x] **Task C1**：可视化红头向导（单位预设、份号、密级★期限、紧急程度、发文字号六角括号、签发人、双行机关）、7 种函线与国标附件说明生成器
- [x] **Task C2**：落款成文日期（含中文大写日期与右空四字居中对齐）、可视化版记沉底（双面偶数页校验）与增强页码
- [x] **Task C3**：便携公文模板仓库（相对路径/存为模板/新建公文）与常用电子签章管理（方案 A：PBKDF2-SHA256 口令门禁 + UI 明文边界提示）
- [x] **Task C4**：公文国标合规体检与清洁定稿脱敏侧边栏（TaskPane：分级检出、定位修复、批注/修订/隐藏文字/元数据脱敏）
- [x] **Task C5**：文件夹级批量工具箱（独立隐藏 Word 实例 + STA 后台线程、上限 ≤50 份 / 合并 ≤30 份、0 孤儿 `WINWORD.EXE`、批量转 PDF / OFD 扩展接口、合并、拆分、按要素归档命名）

### 阶段 C 验收补丁记录
- [x] C2 修复 3 处：`c1.Merge` 返回类型、双面偶数页分页前移、`EstimateRemainingLines` 重复减上边距
- [x] C4 修复 4 处：隐藏文字改为 `DeleteAllHiddenText` 删除而非取消隐藏、`wdFindStop` 防回绕重复检出、`FixLeadingZeroDate` 不再误删「年」、段内标题排除 `HeadingTrailingPeriod` 误报
- [x] C5 修复 2 处：`ExportAsFixedFormat` 的 `OpenAfterExport` 改 `false`（防批量弹几十个 PDF 窗口）、`SplitByPage` 接住 `GoTo()` 返回值且末页取 `bodyRange.End`

### Checkpoint C（终验发布）
- [ ] Word 实机全链路红头文件终验通过
- [ ] **Phase 1 既有功能回归抽测通过**
- [ ] 脱敏副本与印章哈希安全校验通过
- [x] GitHub Actions Release 绿灯（Run `53064692337` success），更新 README 与更新日志
