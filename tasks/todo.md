# Task Checklist: 小恐龙公文排版助手（KongLongGongWen）升级计划

> 详细验收标准、依赖关系与红框国标审计表见 [plan.md](./plan.md)。

## 已确认决策（2026-12-21）
- [x] 默认预设：**机关实务版**（二级楷体加粗、三级仿宋加粗；保留「GB/T 9704—2012 严格版」一键切换）
- [x] 标题序号默认模式：**纯文本序号 + 一键顺号**（同步设置 `OutlineLevel1~4`；保留 Word 自动编号可选模式）
- [x] 宿主兼容范围：**仅适配 Microsoft Word**
- [x] 私有 fork `XeroChina/KongLongGongWen`：无自定义提交；采用 `--depth 1` 浅拉取直接合并至 `d:\Programs\小恐龙公文`

- [x] 构建环境：**GitHub Actions `windows-2022` 云端自动编译打包**（本地零 SDK/VS 占用）
- [x] 签名策略：**条件签名**（无 Secrets 时自动生成自签名测试证书并导出 `.cer`）

---

## Phase 1: Foundation & 红框国标修复
- [x] **CI 基座**：新建 `.github/workflows/build-vsto.yml` 与 `.gitignore`，清理 `FxCopAnalyzers 2.9.2` 失效引用，改为条件签名
- [x] **Task 1**：统一 JSON 配置模型（`Models/FormatPreset.cs`）、多套国标预设（`Services/PresetService.cs`，默认「机关实务版」）与 `WordTransaction` 事务基座（修复 `frmPaperSetup.BtnOK_Click` 漏存配置与 `FormatFontSize` 取整）
- [x] **Task 2**：修复红框内 `正文` 与 `1~4 级标题` 国标缺陷（西文字体保护、清除加粗/斜体、缩进/行距、默认纯文本序号 + `OutlineLevel1~4`、三级半角 `.`、全角括号标签、段内标题快捷按钮）及 `HasSelectionOrConfirm` 全局替换 Bug
- [x] **Task 3**：增强红框 `字体更改`（二号及以上黑体保护一级标题、补充方正仿宋/楷体 GBK 互转、覆盖页眉页脚/文本框、加 `WordTransaction`）、缺失字体自检（`Services/FontAuditService.cs`），并将 `着重号`/`隐藏文字` 移至 `其他 -> 字符标记` 折叠菜单

### Checkpoint 1: 基础合规稳固
- [x] 静态校验通过（`.csproj` XML 良构、Compile 文件 0 缺失、102 个 Ribbon 事件处理器 0 缺失、C# 7.3 语法扫描 0 违规、全角 `%1．` 0 残留）
- [ ] 提交并推送至 `origin/main` 触发 GitHub Actions 首次云端编译打包
- [ ] 下载 Artifact 并在 Microsoft Word 实机安装核验红框所有格式符合 GB/T 9704—2012 及「机关实务版」预设
- [ ] 人工确认 UI 与预设切换效果

---

## Phase 2: 一键智能排版引擎
- [ ] **Task 4**：公文要素识别与一键全文智能排版引擎（支持段内句号前标题、预处理预览与单步撤销）
- [ ] **Task 5**：纯文本序号智能顺号（不限 20、防跳号/重号）与主标题梯形/菱形智能分行

### Checkpoint 2: 一键智能排版闭环
- [ ] 编译零错误、单元测试通过
- [ ] 端到端验证“乱格式草稿 → 一键排版 → 智能分行 → 增删顺号”流程

---

## Phase 3: 全要素公文模板与表格图片规范
- [ ] **Task 6**：可视化单位红头模板库（用户目录持久化）与国标附件说明生成器
- [ ] **Task 7**：落款成文日期智能排版、版记智能沉底（含双面偶数页校验）与增强页码
- [ ] **Task 8**：一键公文表格美化（清缩进、版心撑满、跨页重复表头、三线表/网格切换）与图片规范化

### Checkpoint 3: 全要素排版闭环
- [ ] 编译零错误、单元测试通过
- [ ] 在 Microsoft Word 完整演练一篇全要素正式红头文件并核验版式

---

## Phase 4: 国标体检、脱敏与批量归档
- [ ] **Task 9**：公文国标体检与发文前脱敏侧边栏（TaskPane：分级检出、点击定位、一键修复、批注/修订/隐藏文字/元数据清理）
- [ ] **Task 10**：文件夹级批量处理与智能归档导出（批量排版/转 PDF/OFD 适配/按要素模板重命名归档/文档合并）

### Checkpoint 4: 完整发布验收
- [ ] 全量 Release 编译与单元测试通过
- [ ] 完整跑通 Phase 1~4 核心流程无阻塞
- [ ] 打包清单、版本号与更新日志核验完成
