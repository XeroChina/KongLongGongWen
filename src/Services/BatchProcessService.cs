using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing.Printing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Models;

namespace 公文排版.Services
{
    /// <summary>批量任务模式。</summary>
    public enum BatchTaskMode
    {
        BatchToPdf = 0,
        BatchApplyFormat = 1,
        BatchMerge = 2,
        BatchSplitByPage = 3,
        BatchSmartRenameArchive = 4
    }

    /// <summary>OFD 扩展导出接口（可选外部组件适配，未检测到时应友好提示）。</summary>
    public interface IOfdExporter
    {
        string Name { get; }
        bool IsAvailable();
        void ExportToOfd(string sourceDocPath, string targetOfdPath);
    }

    /// <summary>默认 OFD 导出器：探测常见国产 OFD 虚拟打印机，未安装时返回不可用。</summary>
    public class DefaultOfdExporter : IOfdExporter
    {
        public string Name
        {
            get { return "系统 OFD 虚拟打印机"; }
        }

        public bool IsAvailable()
        {
            return FindOfdPrinterName() != null;
        }

        /// <summary>探测本机名称含 OFD/数科的虚拟打印机；未安装返回 null。</summary>
        private static string FindOfdPrinterName()
        {
            try
            {
                foreach (string printerName in PrinterSettings.InstalledPrinters)
                {
                    string name = printerName ?? string.Empty;
                    if (name.IndexOf("OFD", StringComparison.OrdinalIgnoreCase) >= 0
                        || name.IndexOf("数科", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return name;
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("DefaultOfdExporter.FindOfdPrinterName: " + ex.Message);
            }
            return null;
        }

        /// <summary>
        /// 通过已安装的 OFD 虚拟打印机将文档输出为 .ofd 文件。
        /// 打印机须支持「打印到文件」，否则抛出可理解异常由上层友好提示。
        /// </summary>
        public void ExportToOfd(string sourceDocPath, string targetOfdPath)
        {
            string printer = FindOfdPrinterName();
            if (printer == null)
            {
                throw new NotSupportedException("未检测到可用的 OFD 虚拟打印机，无法导出 OFD。");
            }
            if (string.IsNullOrEmpty(sourceDocPath) || !File.Exists(sourceDocPath))
            {
                throw new FileNotFoundException("待导出 OFD 的源文档不存在。", sourceDocPath);
            }

            MSWord.Application ofdApp = null;
            MSWord.Document doc = null;
            object saveFalse = false;
            object missing = Type.Missing;
            try
            {
                ofdApp = new MSWord.Application();
                ofdApp.Visible = false;
                ofdApp.DisplayAlerts = MSWord.WdAlertLevel.wdAlertsNone;
                ofdApp.ActivePrinter = printer;

                doc = ofdApp.Documents.Open(sourceDocPath, ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing);

                // 打印到文件：OutputFile 参数指定 .ofd 落盘路径，PrintToFile 必须为 true
                object outputFileName = targetOfdPath;
                object printToFile = true;
                doc.PrintOut(ref missing, ref missing, ref missing, ref outputFileName,
                    ref missing, ref missing, ref missing, ref missing, ref missing, ref missing,
                    ref printToFile, ref missing, ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing);
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.Close(ref saveFalse, ref missing, ref missing); }
                    catch (Exception ex) { Debug.WriteLine("DefaultOfdExporter doc.Close: " + ex.Message); }
                    try { Marshal.FinalReleaseComObject(doc); }
                    catch (Exception ex) { Debug.WriteLine("DefaultOfdExporter doc release: " + ex.Message); }
                }
                if (ofdApp != null)
                {
                    try { ofdApp.Quit(ref saveFalse, ref missing, ref missing); }
                    catch (Exception ex) { Debug.WriteLine("DefaultOfdExporter quit: " + ex.Message); }
                    try { Marshal.FinalReleaseComObject(ofdApp); }
                    catch (Exception ex) { Debug.WriteLine("DefaultOfdExporter app release: " + ex.Message); }
                }
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }
    }

    /// <summary>批处理进度通知。</summary>
    public class BatchProgress
    {
        public int Current { get; set; }
        public int Total { get; set; }
        public string CurrentFile { get; set; }
        public string Message { get; set; }
        /// <summary>true 表示仅追加日志，不推进进度条。</summary>
        public bool IsLogOnly { get; set; }
    }

    /// <summary>批处理结果汇总。</summary>
    public class BatchSummary
    {
        public int Total { get; set; }
        public int Succeeded { get; set; }
        public int Failed { get; set; }
        public bool Cancelled { get; set; }
        public string ModeName { get; set; }
        public List<string> Errors = new List<string>();
        public List<string> Outputs = new List<string>();

        public string BuildSummary()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("批处理已结束：" + (string.IsNullOrEmpty(ModeName) ? string.Empty : ModeName));
            sb.AppendLine("· 共 " + Total + " 份，成功 " + Succeeded + " 份，失败 " + Failed + " 份");
            if (Cancelled) sb.AppendLine("· 任务已被用户取消，已处理的部分已落盘");
            if (Errors.Count > 0)
            {
                sb.AppendLine("· 失败明细：");
                for (int i = 0; i < Errors.Count && i < 10; i++) sb.AppendLine("  " + Errors[i]);
                if (Errors.Count > 10) sb.AppendLine("  …… 其余 " + (Errors.Count - 10) + " 条已写入日志");
            }
            return sb.ToString();
        }
    }

    /// <summary>批处理请求参数。</summary>
    public class BatchRequest
    {
        public BatchTaskMode Mode { get; set; }
        public List<string> Files = new List<string>();
        public string OutputDirectory { get; set; }
        public FormatPreset Preset { get; set; }
        public AutoFormatOptions FormatOptions { get; set; }
        public Action<MSWord.Range, FontSpec, FormatPreset> ApplyFontSpecAction { get; set; }
        public bool TryExportOfd { get; set; }

        public string ModeName
        {
            get
            {
                switch (Mode)
                {
                    case BatchTaskMode.BatchToPdf: return "批量转 PDF";
                    case BatchTaskMode.BatchApplyFormat: return "批量一键排版";
                    case BatchTaskMode.BatchMerge: return "批量合并";
                    case BatchTaskMode.BatchSplitByPage: return "按页拆分";
                    case BatchTaskMode.BatchSmartRenameArchive: return "智能重命名归档";
                    default: return "批量处理";
                }
            }
        }
    }

    /// <summary>
    /// Task C5 文件夹级批量工具箱：全部 Word 操作在独立 STA 后台线程 + 独立隐藏实例中执行，
    /// 绝不复用用户正在编辑的 WordApp；完整 finally 释放确保 0 孤儿 WINWORD.EXE。
    /// </summary>
    public static class BatchProcessService
    {
        public const int MaxBatchCount = 50;
        public const int MaxMergeCount = 30;
        public const int MaxMergePages = 300;

        private static readonly Regex DocCodeRegex = new Regex(
            @"[\u4e00-\u9fa5]{1,12}?〔\d{4}〕\s*\d{1,5}\s*号?", RegexOptions.Compiled);
        private static readonly Regex DocCodePlainRegex = new Regex(
            @"[\u4e00-\u9fa5]{1,12}?[\[\(（【]\s*\d{4}\s*[\]\)）】]\s*\d{1,5}\s*号?", RegexOptions.Compiled);
        private static readonly Regex DateTextRegex = new Regex(
            @"\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日", RegexOptions.Compiled);

        #region 纯 C# 可测：文件名清洗与归档命名

        /// <summary>剔除非法文件名字符、折叠空白、限长 ≤ 80 字符。</summary>
        public static string SanitizeFileName(string name)
        {
            if (string.IsNullOrEmpty(name)) return string.Empty;

            StringBuilder sb = new StringBuilder(name.Length);
            bool lastWasSpace = false;
            for (int i = 0; i < name.Length; i++)
            {
                char c = name[i];
                if (c == '\\' || c == '/' || c == ':' || c == '*' || c == '?' || c == '"'
                    || c == '<' || c == '>' || c == '|')
                {
                    continue;
                }
                if (char.IsControl(c)) continue;
                if (c == ' ' || c == '\t' || c == '\u3000' || c == '\r' || c == '\n')
                {
                    if (lastWasSpace) continue;
                    lastWasSpace = true;
                    sb.Append(' ');
                    continue;
                }
                lastWasSpace = false;
                sb.Append(c);
            }

            string cleaned = sb.ToString().Trim(' ', '.').Trim();
            if (cleaned.Length > 80) cleaned = cleaned.Substring(0, 80).Trim(' ', '.');
            return cleaned;
        }

        /// <summary>拼接 {发文字号}_{标题}_{日期}，缺失字段自动省略不留多余下划线。</summary>
        public static string BuildSmartArchiveName(string docCode, string title, string dateText, string fallbackName)
        {
            List<string> parts = new List<string>();
            AppendPart(parts, docCode);
            AppendPart(parts, title);
            AppendPart(parts, dateText);

            if (parts.Count == 0) AppendPart(parts, fallbackName);
            if (parts.Count == 0) parts.Add("未命名文档");

            return SanitizeFileName(string.Join("_", parts.ToArray()));
        }

        private static void AppendPart(List<string> parts, string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return;
            string cleaned = raw.Replace("\r", " ").Replace("\n", " ").Trim();
            if (cleaned.Length > 0) parts.Add(cleaned);
        }

        /// <summary>同名文件自动追加 _2、_3…，绝不覆写。</summary>
        public static string EnsureUniquePath(string targetPath)
        {
            if (string.IsNullOrEmpty(targetPath)) return targetPath;
            if (!File.Exists(targetPath)) return targetPath;

            string dir = Path.GetDirectoryName(targetPath);
            string name = Path.GetFileNameWithoutExtension(targetPath);
            string ext = Path.GetExtension(targetPath);
            for (int i = 2; i < 10000; i++)
            {
                string candidate = Path.Combine(dir ?? string.Empty, name + "_" + i + ext);
                if (!File.Exists(candidate)) return candidate;
            }
            return Path.Combine(dir ?? string.Empty, name + "_" + Guid.NewGuid().ToString("N") + ext);
        }

        #endregion

        #region 选区另存（对接 btnSplitSelection）

        /// <summary>将当前选区另存为独立 .docx；无选区时提示并返回空串。</summary>
        public static string SaveSelectionAsNewDocument(MSWord.Application currentApp)
        {
            if (currentApp == null) return string.Empty;

            MSWord.Range selection = null;
            try
            {
                selection = currentApp.Selection.Range;
                if (selection == null || selection.Text == null || selection.Text.Trim().Length == 0)
                {
                    System.Windows.Forms.MessageBox.Show("请先在文档中选中要另存的文本内容。", "选区另存",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                    return string.Empty;
                }

                string suggested = SanitizeFileName(selection.Paragraphs[1].Range.Text);
                if (suggested.Length > 20) suggested = suggested.Substring(0, 20);
                if (suggested.Length == 0) suggested = "新文档";

                using (System.Windows.Forms.SaveFileDialog dlg = new System.Windows.Forms.SaveFileDialog())
                {
                    dlg.AddExtension = true;
                    dlg.Title = "将所选内容另存为独立文档";
                    dlg.DefaultExt = "docx";
                    dlg.Filter = "Word 文档 (*.docx)|*.docx";
                    dlg.FileName = suggested;
                    if (dlg.ShowDialog() != System.Windows.Forms.DialogResult.OK) return string.Empty;

                    selection.ExportFragment(dlg.FileName, MSWord.WdSaveFormat.wdFormatXMLDocument);
                    return dlg.FileName;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("BatchProcessService.SaveSelectionAsNewDocument: " + ex.Message);
                System.Windows.Forms.MessageBox.Show(ex.Message, "选区另存失败",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Exclamation);
                return string.Empty;
            }
            finally
            {
                if (selection != null) Marshal.FinalReleaseComObject(selection);
            }
        }

        #endregion

        #region 异步入口（独立 STA 后台线程 + 独立隐藏实例）

        /// <summary>
        /// 启动批量任务：内部新建 STA 后台线程与独立隐藏 Word 实例，
        /// 进度/结果回调在后台线程触发（UI 侧需自行 BeginInvoke），支持 CancellationToken 取消。
        /// </summary>
        public static void RunBatchAsync(BatchRequest request, Action<BatchProgress> onProgress,
            Action<BatchSummary> onCompleted, CancellationToken token)
        {
            if (request == null || request.Files == null || request.Files.Count == 0)
            {
                if (onCompleted != null)
                {
                    onCompleted(new BatchSummary
                    {
                        Total = 0,
                        Succeeded = 0,
                        Failed = 0,
                        ModeName = request == null ? string.Empty : request.ModeName,
                        Errors = new List<string> { "未选择任何待处理文件。" }
                    });
                }
                return;
            }

            Thread thread = new Thread(delegate() { RunBatchCore(request, onProgress, onCompleted, token); });
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
        }

        private static void RunBatchCore(BatchRequest request, Action<BatchProgress> onProgress,
            Action<BatchSummary> onCompleted, CancellationToken token)
        {
            BatchSummary summary = new BatchSummary
            {
                Total = request.Files.Count,
                ModeName = request.ModeName
            };

            MSWord.Application bgApp = null;
            try
            {
                bgApp = new MSWord.Application();
                bgApp.Visible = false;
                bgApp.DisplayAlerts = MSWord.WdAlertLevel.wdAlertsNone;
                bgApp.ScreenUpdating = false;

                EnsureOutputDirectory(request.OutputDirectory);

                if (request.Mode == BatchTaskMode.BatchMerge)
                {
                    RunMerge(bgApp, request, summary, onProgress, token);
                }
                else
                {
                    for (int i = 0; i < request.Files.Count; i++)
                    {
                        if (token.IsCancellationRequested)
                        {
                            summary.Cancelled = true;
                            break;
                        }

                        string file = request.Files[i];
                        Report(onProgress, i + 1, request.Files.Count, file, "正在处理…", false);

                        try
                        {
                            bool ok = RunSingle(bgApp, request, file, summary, onProgress, token);
                            if (ok) summary.Succeeded++;
                            else summary.Failed++;
                        }
                        catch (Exception ex)
                        {
                            summary.Failed++;
                            summary.Errors.Add(Path.GetFileName(file) + " → " + ex.Message);
                            Debug.WriteLine("BatchProcessService.RunBatchCore " + file + ": " + ex.Message);
                            Report(onProgress, i + 1, request.Files.Count, file, "失败：" + ex.Message, true);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("BatchProcessService.RunBatchCore fatal: " + ex.Message);
                int finished = summary.Succeeded + summary.Failed;
                if (request.Files.Count > finished) summary.Failed += request.Files.Count - finished;
                summary.Errors.Add("批量引擎异常：" + ex.Message);
            }
            finally
            {
                ReleaseApplication(bgApp);
            }

            if (onCompleted != null)
            {
                try { onCompleted(summary); }
                catch (Exception ex) { Debug.WriteLine("BatchProcessService.onCompleted: " + ex.Message); }
            }
        }

        private static bool RunSingle(MSWord.Application bgApp, BatchRequest request, string file,
            BatchSummary summary, Action<BatchProgress> onProgress, CancellationToken token)
        {
            if (request.Mode == BatchTaskMode.BatchSmartRenameArchive)
            {
                return RunArchive(bgApp, request, file, summary, onProgress, token);
            }

            MSWord.Document doc = null;
            object saveFalse = false;
            object missing = Type.Missing;
            try
            {
                doc = bgApp.Documents.Open(file, ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing, ref missing);

                string baseName = Path.GetFileNameWithoutExtension(file);
                switch (request.Mode)
                {
                    case BatchTaskMode.BatchToPdf:
                        return ExportPdf(bgApp, doc, file, baseName, request, summary, onProgress);
                    case BatchTaskMode.BatchApplyFormat:
                        AutoFormatService.Execute(bgApp, request.Preset,
                            request.FormatOptions ?? new AutoFormatOptions(), request.ApplyFontSpecAction);
                        string outDocx = EnsureUniquePath(Path.Combine(request.OutputDirectory, baseName + "_已排版.docx"));
                        doc.SaveAs2(outDocx, MSWord.WdSaveFormat.wdFormatXMLDocument);
                        AddOutput(summary, outDocx);
                        Report(onProgress, 0, 0, file, "已套用「" +
                            (request.Preset != null ? request.Preset.DisplayName : "当前预设") + "」→ " + Path.GetFileName(outDocx), true);
                        return true;
                    case BatchTaskMode.BatchSplitByPage:
                        return SplitByPage(bgApp, doc, request, baseName, summary, onProgress, token);
                    default:
                        return false;
                }
            }
            finally
            {
                CloseDocument(doc, ref saveFalse, ref missing);
            }
        }

        #endregion

        #region 各模式实现

        private static bool ExportPdf(MSWord.Application bgApp, MSWord.Document doc, string file,
            string baseName, BatchRequest request, BatchSummary summary, Action<BatchProgress> onProgress)
        {
            string pdfPath = EnsureUniquePath(Path.Combine(request.OutputDirectory, baseName + ".pdf"));
            // OpenAfterExport 必须为 false，否则批量转换会连续弹出几十个 PDF 窗口
            doc.ExportAsFixedFormat(pdfPath, MSWord.WdExportFormat.wdExportFormatPDF, false,
                0, 0, 0, 0, 0, false, false,
                MSWord.WdExportCreateBookmarks.wdExportCreateHeadingBookmarks);
            AddOutput(summary, pdfPath);
            Report(onProgress, 0, 0, file, "已导出 PDF：" + Path.GetFileName(pdfPath), true);

            if (request.TryExportOfd)
            {
                DefaultOfdExporter exporter = new DefaultOfdExporter();
                if (exporter.IsAvailable())
                {
                    try
                    {
                        string ofdPath = EnsureUniquePath(Path.Combine(request.OutputDirectory, baseName + ".ofd"));
                        exporter.ExportToOfd(file, ofdPath);
                        AddOutput(summary, ofdPath);
                        Report(onProgress, 0, 0, file, "已导出 OFD：" + Path.GetFileName(ofdPath), true);
                    }
                    catch (Exception ex)
                    {
                        Report(onProgress, 0, 0, file, "OFD 导出失败（不影响 PDF）：" + ex.Message, true);
                    }
                }
                else
                {
                    Report(onProgress, 0, 0, file, "未检测到 OFD 虚拟打印机，已跳过 OFD 导出（PDF 不受影响）。", true);
                }
            }
            return true;
        }

        private static bool SplitByPage(MSWord.Application bgApp, MSWord.Document doc, BatchRequest request,
            string baseName, BatchSummary summary, Action<BatchProgress> onProgress, CancellationToken token)
        {
            int pages = 0;
            try { pages = doc.ComputeStatistics(MSWord.WdStatistic.wdStatisticPages); }
            catch (Exception ex) { Debug.WriteLine("BatchProcessService.SplitByPage pages: " + ex.Message); }
            if (pages < 1) pages = 1;

            int made = 0;
            for (int i = 1; i <= pages; i++)
            {
                if (token.IsCancellationRequested) break;

                MSWord.Range startRange = null;
                MSWord.Range endRange = null;
                MSWord.Range pageRange = null;
                MSWord.Range bodyRange = null;
                MSWord.Document newDoc = null;
                object saveFalse = false;
                object missing = Type.Missing;
                try
                {
                    MSWord.Range sTmp = doc.Content;
                    startRange = sTmp.GoTo(MSWord.WdGoToItem.wdGoToPage,
                        MSWord.WdGoToDirection.wdGoToAbsolute, i);
                    Marshal.FinalReleaseComObject(sTmp);

                    int start = startRange.Start;
                    int end;
                    if (i < pages)
                    {
                        MSWord.Range eTmp = doc.Content;
                        endRange = eTmp.GoTo(MSWord.WdGoToItem.wdGoToPage,
                            MSWord.WdGoToDirection.wdGoToAbsolute, i + 1);
                        Marshal.FinalReleaseComObject(eTmp);
                        end = endRange.Start;
                    }
                    else
                    {
                        bodyRange = doc.Content;
                        end = bodyRange.End;
                    }
                    if (end <= start) continue;

                    pageRange = doc.Range(start, end);
                    newDoc = bgApp.Documents.Add();
                    pageRange.Copy();
                    newDoc.Content.PasteAndFormat(MSWord.WdRecoveryType.wdFormatOriginalFormatting);

                    string outPath = EnsureUniquePath(Path.Combine(request.OutputDirectory, baseName + "_第" + i + "页.docx"));
                    newDoc.SaveAs2(outPath, MSWord.WdSaveFormat.wdFormatXMLDocument);
                    AddOutput(summary, outPath);
                    made++;
                }
                finally
                {
                    if (bodyRange != null) Marshal.FinalReleaseComObject(bodyRange);
                    if (pageRange != null) Marshal.FinalReleaseComObject(pageRange);
                    if (endRange != null) Marshal.FinalReleaseComObject(endRange);
                    if (startRange != null) Marshal.FinalReleaseComObject(startRange);
                    CloseDocument(newDoc, ref saveFalse, ref missing);
                }
            }

            Report(onProgress, 0, 0, baseName, made > 0 ? "已拆分为 " + made + " 个单页文档。" : "未能按页拆分。", true);
            return made > 0;
        }

        private static void RunMerge(MSWord.Application bgApp, BatchRequest request, BatchSummary summary,
            Action<BatchProgress> onProgress, CancellationToken token)
        {
            MSWord.Document merged = null;
            object saveFalse = false;
            object missing = Type.Missing;
            int mergedCount = 0;
            int totalPages = 0;
            try
            {
                merged = bgApp.Documents.Add();

                for (int i = 0; i < request.Files.Count; i++)
                {
                    if (token.IsCancellationRequested)
                    {
                        summary.Cancelled = true;
                        break;
                    }

                    string file = request.Files[i];
                    Report(onProgress, i + 1, request.Files.Count, file, "正在合并…", false);

                    MSWord.Document src = null;
                    try
                    {
                        src = bgApp.Documents.Open(file, ref missing, ref missing, ref missing, ref missing,
                            ref missing, ref missing, ref missing, ref missing, ref missing, ref missing,
                            ref missing, ref missing, ref missing, ref missing, ref missing);

                        int pages = 0;
                        try { pages = src.ComputeStatistics(MSWord.WdStatistic.wdStatisticPages); }
                        catch (Exception ex) { Debug.WriteLine("BatchProcessService.RunMerge pages: " + ex.Message); }
                        totalPages += pages;

                        if (mergedCount > 0)
                        {
                            MSWord.Range breakRange = merged.Content;
                            breakRange.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);
                            breakRange.InsertBreak(MSWord.WdBreakType.wdSectionBreakNextPage);
                            Marshal.FinalReleaseComObject(breakRange);
                        }

                        MSWord.Range srcRange = src.Content;
                        srcRange.Copy();
                        MSWord.Range destRange = merged.Content;
                        destRange.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);
                        destRange.PasteAndFormat(MSWord.WdRecoveryType.wdFormatOriginalFormatting);
                        Marshal.FinalReleaseComObject(destRange);
                        Marshal.FinalReleaseComObject(srcRange);

                        mergedCount++;
                        if (mergedCount % 5 == 0)
                        {
                            try { merged.UndoClear(); }
                            catch (Exception ex) { Debug.WriteLine("BatchProcessService.UndoClear: " + ex.Message); }
                        }
                    }
                    catch (Exception ex)
                    {
                        summary.Failed++;
                        summary.Errors.Add(Path.GetFileName(file) + " → " + ex.Message);
                        Debug.WriteLine("BatchProcessService.RunMerge item " + file + ": " + ex.Message);
                        Report(onProgress, i + 1, request.Files.Count, file, "合并失败：" + ex.Message, true);
                    }
                    finally
                    {
                        CloseDocument(src, ref saveFalse, ref missing);
                    }
                }

                if (mergedCount > 0)
                {
                    string outPath = EnsureUniquePath(Path.Combine(request.OutputDirectory, "合并文档.docx"));
                    merged.SaveAs2(outPath, MSWord.WdSaveFormat.wdFormatXMLDocument);
                    summary.Succeeded = mergedCount;
                    AddOutput(summary, outPath);
                    Report(onProgress, 0, 0, "合并文档", "已合并 " + mergedCount + " 份，累计约 " + totalPages + " 页。", true);
                }
            }
            finally
            {
                CloseDocument(merged, ref saveFalse, ref missing);
            }
        }

        private static bool RunArchive(MSWord.Application bgApp, BatchRequest request, string file,
            BatchSummary summary, Action<BatchProgress> onProgress, CancellationToken token)
        {
            MSWord.Document doc = null;
            object saveFalse = false;
            object missing = Type.Missing;
            try
            {
                doc = bgApp.Documents.Open(file, ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing, ref missing);

                string docCode;
                string title;
                string dateText;
                ExtractArchiveFields(doc, out docCode, out title, out dateText);

                string name = BuildSmartArchiveName(docCode, title, dateText,
                    Path.GetFileNameWithoutExtension(file));
                string ext = Path.GetExtension(file);
                if (string.IsNullOrEmpty(ext)) ext = ".docx";
                string target = EnsureUniquePath(Path.Combine(request.OutputDirectory, name + ext));

                File.Copy(file, target, false);
                AddOutput(summary, target);
                Report(onProgress, 0, 0, file, "归档为：" + Path.GetFileName(target), true);
                return true;
            }
            finally
            {
                CloseDocument(doc, ref saveFalse, ref missing);
            }
        }

        /// <summary>从文档正文提取发文字号、主标题与成文日期（纯文本正则，缺失返回空串）。</summary>
        private static void ExtractArchiveFields(MSWord.Document doc, out string docCode, out string title,
            out string dateText)
        {
            docCode = string.Empty;
            title = string.Empty;
            dateText = string.Empty;

            string content = string.Empty;
            try { content = doc.Content.Text ?? string.Empty; }
            catch (Exception ex) { Debug.WriteLine("BatchProcessService.ExtractArchiveFields: " + ex.Message); }
            if (content.Length == 0) return;

            Match codeMatch = DocCodeRegex.Match(content);
            if (!codeMatch.Success) codeMatch = DocCodePlainRegex.Match(content);
            if (codeMatch.Success) docCode = codeMatch.Value.Trim();

            Match dateMatch = DateTextRegex.Match(content);
            if (dateMatch.Success) dateText = dateMatch.Value.Trim();

            string[] lines = content.Replace("\r", "\n").Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                string line = (lines[i] ?? string.Empty).Trim();
                if (line.Length < 4) continue;
                if (DocCodeRegex.IsMatch(line) || DocCodePlainRegex.IsMatch(line) || DateTextRegex.IsMatch(line)) continue;
                title = line;
                break;
            }
            if (title.Length > 60) title = title.Substring(0, 60);
        }

        #endregion

        #region COM 释放与工具

        private static void CloseDocument(MSWord.Document doc, ref object saveFalse, ref object missing)
        {
            if (doc == null) return;
            try
            {
                doc.Close(ref saveFalse, ref missing, ref missing);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("BatchProcessService.CloseDocument: " + ex.Message);
            }
            try { Marshal.FinalReleaseComObject(doc); }
            catch (Exception ex) { Debug.WriteLine("BatchProcessService.ReleaseDoc: " + ex.Message); }
        }

        private static void ReleaseApplication(MSWord.Application bgApp)
        {
            if (bgApp == null) return;
            object saveFalse = false;
            object missing = Type.Missing;
            try
            {
                bgApp.Quit(ref saveFalse, ref missing, ref missing);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("BatchProcessService.Quit: " + ex.Message);
            }
            try { Marshal.FinalReleaseComObject(bgApp); }
            catch (Exception ex) { Debug.WriteLine("BatchProcessService.ReleaseApp: " + ex.Message); }

            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        private static void EnsureOutputDirectory(string dir)
        {
            if (string.IsNullOrEmpty(dir)) return;
            try
            {
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("BatchProcessService.EnsureOutputDirectory: " + ex.Message);
            }
        }

        private static void AddOutput(BatchSummary summary, string path)
        {
            if (summary == null || string.IsNullOrEmpty(path)) return;
            if (summary.Outputs.Count < 500) summary.Outputs.Add(path);
        }

        private static void Report(Action<BatchProgress> onProgress, int current, int total, string file,
            string message, bool logOnly)
        {
            if (onProgress == null) return;
            try
            {
                onProgress(new BatchProgress
                {
                    Current = current,
                    Total = total,
                    CurrentFile = file,
                    Message = message,
                    IsLogOnly = logOnly
                });
            }
            catch (Exception ex)
            {
                Debug.WriteLine("BatchProcessService.Report: " + ex.Message);
            }
        }

        #endregion
    }
}
