using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using MSOffice = Microsoft.Office.Core;

namespace 公文排版.Services
{
    /// <summary>清洁定稿脱敏选项。</summary>
    public class SanitizeOptions
    {
        /// <summary>删除全部批注</summary>
        public bool DeleteAllComments { get; set; }
        /// <summary>接受全部修订并停止修订</summary>
        public bool AcceptAllRevisionsAndStopTracking { get; set; }
        /// <summary>清除隐藏文字</summary>
        public bool RemoveHiddenText { get; set; }
        /// <summary>擦除文档元数据</summary>
        public bool ClearMetadata { get; set; }
        /// <summary>另存为脱敏副本（不破坏原工作稿）</summary>
        public bool SaveAsDesensitizedCopy { get; set; }

        public SanitizeOptions()
        {
            DeleteAllComments = true;
            AcceptAllRevisionsAndStopTracking = true;
            RemoveHiddenText = true;
            ClearMetadata = true;
            SaveAsDesensitizedCopy = true;
        }
    }

    /// <summary>清洁定稿统计报告。</summary>
    public class SanitizeReport
    {
        public int CommentsRemoved { get; set; }
        public int RevisionsAccepted { get; set; }
        public int HiddenRunsCleared { get; set; }
        public bool MetadataCleared { get; set; }
        public string OutputPath { get; set; }
        public bool Succeeded { get; set; }

        public string BuildSummary()
        {
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            sb.AppendLine("清洁定稿脱敏已完成：");
            sb.AppendLine("· 删除批注：" + CommentsRemoved + " 处");
            sb.AppendLine("· 接受修订：" + RevisionsAccepted + " 处");
            sb.AppendLine("· 清除隐藏文字：" + HiddenRunsCleared + " 处");
            sb.AppendLine("· 元数据擦除：" + (MetadataCleared ? "已完成" : "未执行"));
            sb.AppendLine("· 输出文件：" + (string.IsNullOrEmpty(OutputPath) ? "（当前文档）" : OutputPath));
            return sb.ToString();
        }
    }

    /// <summary>
    /// Task C4：清洁定稿与脱敏清理（完全离线）。
    /// 默认另存为「原文件名_定稿脱敏.docx」后再清理，不破坏原工作稿。
    /// </summary>
    public static class SanitizeService
    {
        private const string Suffix = "_定稿脱敏";

        /// <summary>执行清洁定稿脱敏，返回统计报告。</summary>
        public static SanitizeReport ExecuteSanitize(MSWord.Application app, SanitizeOptions options)
        {
            SanitizeReport report = new SanitizeReport();
            if (app == null || app.Documents.Count == 0) return report;
            if (options == null) options = new SanitizeOptions();

            MSWord.Document doc = app.ActiveDocument;

            // 先落盘为脱敏副本：后续清理仅作用于副本，原件保持不动
            if (options.SaveAsDesensitizedCopy)
            {
                string target = PrepareCopyPath(doc);
                if (string.IsNullOrEmpty(target))
                {
                    report.Succeeded = false;
                    return report;
                }

                try
                {
                    doc.SaveAs2(target);
                    report.OutputPath = target;
                    doc = app.ActiveDocument;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("SanitizeService.SaveAs2 before: " + ex.Message);
                    MessageBox.Show("另存脱敏副本失败：" + ex.Message, "清洁定稿脱敏",
                        MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    report.Succeeded = false;
                    return report;
                }
            }

            WordTransaction.Run(app, "清洁定稿与脱敏清理", delegate
            {
                if (options.AcceptAllRevisionsAndStopTracking)
                {
                    try
                    {
                        report.RevisionsAccepted = doc.Revisions.Count;
                        if (report.RevisionsAccepted > 0) doc.Revisions.AcceptAll();
                        doc.TrackRevisions = false;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("SanitizeService.Revisions: " + ex.Message);
                    }
                }

                if (options.DeleteAllComments)
                {
                    try
                    {
                        report.CommentsRemoved = doc.Comments.Count;
                        while (doc.Comments.Count > 0)
                        {
                            doc.Comments[doc.Comments.Count].Delete();
                        }
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("SanitizeService.Comments: " + ex.Message);
                    }
                }

                if (options.RemoveHiddenText)
                {
                    report.HiddenRunsCleared = ComplianceAuditService.DeleteAllHiddenText(doc);
                }

                if (options.ClearMetadata)
                {
                    report.MetadataCleared = ClearMetadata(doc);
                }
            });

            if (options.SaveAsDesensitizedCopy)
            {
                try
                {
                    doc.Save();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("SanitizeService.Save after: " + ex.Message);
                }
            }

            report.Succeeded = true;
            return report;
        }

        /// <summary>确定脱敏副本路径：已保存则同目录加后缀，未保存则弹另存为对话框。</summary>
        private static string PrepareCopyPath(MSWord.Document doc)
        {
            string full = string.Empty;
            try { full = doc.FullName ?? string.Empty; }
            catch (Exception ex) { Debug.WriteLine("SanitizeService.FullName: " + ex.Message); }

            if (!string.IsNullOrEmpty(full) && File.Exists(full))
            {
                string name = Path.GetFileNameWithoutExtension(full);
                if (name.EndsWith(Suffix, StringComparison.Ordinal)) return full;

                string dir = Path.GetDirectoryName(full);
                string ext = Path.GetExtension(full);
                if (string.IsNullOrEmpty(ext)) ext = ".docx";
                string copyPath = Path.Combine(dir ?? string.Empty, name + Suffix + ext);
                return copyPath;
            }

            using (SaveFileDialog dlg = new SaveFileDialog())
            {
                dlg.Title = "另存脱敏副本";
                dlg.Filter = "Word 文档 (*.docx)|*.docx|Word 97-2003 文档 (*.doc)|*.doc";
                dlg.FileName = "定稿脱敏.docx";
                if (dlg.ShowDialog() != DialogResult.OK) return null;
                return dlg.FileName;
            }
        }

        /// <summary>擦除内置与自定义文档元数据（使用显式类型转换，不依赖后期绑定）。</summary>
        private static bool ClearMetadata(MSWord.Document doc)
        {
            bool anySuccess = false;
            try
            {
                MSOffice.DocumentProperties props = (MSOffice.DocumentProperties)doc.BuiltInDocumentProperties;
                string[] names = new string[]
                {
                    "Author", "Last Author", "Company", "Manager", "Title",
                    "Subject", "Keywords", "Comments", "Category", "Hyperlink Base"
                };
                for (int i = 0; i < names.Length; i++)
                {
                    try
                    {
                        props[names[i]].Value = string.Empty;
                        anySuccess = true;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("SanitizeService.builtin " + names[i] + ": " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("SanitizeService.BuiltInDocumentProperties: " + ex.Message);
            }

            try
            {
                MSOffice.DocumentProperties custom = (MSOffice.DocumentProperties)doc.CustomDocumentProperties;
                for (int i = custom.Count; i >= 1; i--)
                {
                    try { custom[i].Delete(); }
                    catch (Exception ex) { Debug.WriteLine("SanitizeService.custom delete: " + ex.Message); }
                }
                anySuccess = true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("SanitizeService.CustomDocumentProperties: " + ex.Message);
            }

            try
            {
                doc.RemoveDocumentInformation(MSWord.WdRemoveDocInfoType.wdRDIAll);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("SanitizeService.RemoveDocumentInformation: " + ex.Message);
            }

            return anySuccess;
        }
    }
}
