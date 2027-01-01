using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Models;

namespace 公文排版.Services
{
    /// <summary>模板仓库中的单个模板条目。</summary>
    public class TemplateItem
    {
        /// <summary>模板名称（不含扩展名）</summary>
        public string Name { get; set; }
        /// <summary>模板扩展名（小写，含点）</summary>
        public string Extension { get; set; }
        /// <summary>模板完整路径</summary>
        public string FullPath { get; set; }
        /// <summary>最后修改时间</summary>
        public DateTime LastWriteTime { get; set; }
        /// <summary>字节大小</summary>
        public long SizeBytes { get; set; }
    }

    /// <summary>
    /// Task C3：便携公文模板仓库。目录绑定持久化为便携相对路径，新建公文始终通过
    /// Documents.Add(templatePath) 生成副本，绝不直接覆写原模板。
    /// </summary>
    public static class TemplateRepoService
    {
        private static readonly string[] TemplateExtensions = new string[]
        {
            ".docx", ".dotx", ".doc", ".dot"
        };

        /// <summary>模板目录（未配置时默认为数据根目录下的 Templates，不存在则自动创建）。</summary>
        public static string GetTemplateFolder()
        {
            string configured = string.Empty;
            try
            {
                configured = PresetService.Current.GetAppPreferences().TemplateRepoPath;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TemplateRepoService.GetTemplateFolder read: " + ex.Message);
            }

            string folder = string.Empty;
            if (!string.IsNullOrWhiteSpace(configured))
            {
                folder = PresetService.Current.ResolveUserPath(configured);
            }
            if (string.IsNullOrWhiteSpace(folder))
            {
                folder = Path.Combine(PresetService.Current.DataRootDirectory, "Templates");
            }

            try
            {
                if (!Directory.Exists(folder)) Directory.CreateDirectory(folder);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TemplateRepoService.GetTemplateFolder create: " + ex.Message);
            }
            return folder;
        }

        /// <summary>设置模板目录（便携模式下存相对路径并立即保存配置）。</summary>
        public static void SetTemplateFolder(string folderPath)
        {
            string stored = string.Empty;
            if (!string.IsNullOrWhiteSpace(folderPath))
            {
                string full = folderPath;
                try { full = Path.GetFullPath(folderPath); }
                catch (Exception ex)
                {
                    Debug.WriteLine("TemplateRepoService.SetTemplateFolder normalize: " + ex.Message);
                }
                stored = PresetService.Current.ToPortableRelativePath(full);
            }

            AppPreferences prefs = PresetService.Current.GetAppPreferences();
            prefs.TemplateRepoPath = stored;
            PresetService.Current.Save();
        }

        /// <summary>列出模板目录下的全部模板文件。</summary>
        public static List<TemplateItem> ListTemplates()
        {
            return ListTemplates(null);
        }

        /// <summary>列出指定目录（为空时取当前模板目录）下的全部模板文件。</summary>
        public static List<TemplateItem> ListTemplates(string folder)
        {
            List<TemplateItem> list = new List<TemplateItem>();
            string dir = string.IsNullOrWhiteSpace(folder) ? GetTemplateFolder() : folder;
            if (string.IsNullOrWhiteSpace(dir) || !Directory.Exists(dir)) return list;

            string[] files;
            try
            {
                files = Directory.GetFiles(dir);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TemplateRepoService.ListTemplates: " + ex.Message);
                return list;
            }

            for (int i = 0; i < files.Length; i++)
            {
                string file = files[i];
                try
                {
                    string fileName = Path.GetFileName(file);
                    if (fileName.StartsWith("~$", StringComparison.Ordinal)) continue;

                    string ext = Path.GetExtension(fileName);
                    if (string.IsNullOrEmpty(ext)) continue;
                    ext = ext.ToLowerInvariant();
                    if (Array.IndexOf(TemplateExtensions, ext) < 0) continue;

                    FileInfo info = new FileInfo(file);
                    list.Add(new TemplateItem
                    {
                        Name = Path.GetFileNameWithoutExtension(fileName),
                        Extension = ext,
                        FullPath = info.FullName,
                        LastWriteTime = info.LastWriteTime,
                        SizeBytes = info.Length
                    });
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("TemplateRepoService.ListTemplates item: " + ex.Message);
                }
            }

            list.Sort(delegate(TemplateItem a, TemplateItem b)
            {
                return b.LastWriteTime.CompareTo(a.LastWriteTime);
            });
            return list;
        }

        /// <summary>基于模板新建公文（复制出新文档，原模板文件不被修改）。</summary>
        public static MSWord.Document CreateDocumentFromTemplate(MSWord.Application app, string templatePath)
        {
            if (app == null) return null;
            if (string.IsNullOrWhiteSpace(templatePath))
            {
                throw new ArgumentException("模板路径不能为空。", "templatePath");
            }
            if (!File.Exists(templatePath))
            {
                throw new FileNotFoundException("未找到模板文件。", templatePath);
            }
            return app.Documents.Add(templatePath);
        }

        /// <summary>
        /// 将当前文档副本保存到模板目录（不改变当前编辑句柄）。
        /// 文档尚未保存时先提示用户保存，再执行复制。
        /// </summary>
        public static string SaveCurrentAsTemplate(MSWord.Application app, string templateName)
        {
            if (app == null || app.Documents.Count == 0) return null;

            string name = SanitizeFileName(templateName);
            if (name.Length == 0)
            {
                MessageBox.Show("请填写模板名称。", "当前文档存为模板",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return null;
            }

            MSWord.Document doc = app.ActiveDocument;
            string folder = GetTemplateFolder();

            string sourceFull = string.Empty;
            try { sourceFull = doc.FullName; }
            catch (Exception ex)
            {
                Debug.WriteLine("TemplateRepoService.SaveCurrentAsTemplate fullname: " + ex.Message);
            }

            if (string.IsNullOrWhiteSpace(sourceFull) || !File.Exists(sourceFull))
            {
                MessageBox.Show("当前文档尚未保存到磁盘，请先用 Word「保存」后再存为模板。", "当前文档存为模板",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return null;
            }

            string ext = Path.GetExtension(sourceFull);
            if (!IsTemplateExtension(ext)) ext = ".docx";
            ext = ext.ToLowerInvariant();

            string target = Path.Combine(folder, name + ext);
            int index = 1;
            while (File.Exists(target) || PathsEqual(target, sourceFull))
            {
                index++;
                target = Path.Combine(folder, name + "_" + index + ext);
            }

            File.Copy(sourceFull, target, false);
            return target;
        }

        /// <summary>判断扩展名是否为受支持的模板类型。</summary>
        public static bool IsTemplateExtension(string extension)
        {
            if (string.IsNullOrWhiteSpace(extension)) return false;
            return Array.IndexOf(TemplateExtensions, extension.Trim().ToLowerInvariant()) >= 0;
        }

        private static bool PathsEqual(string a, string b)
        {
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return false;
            try
            {
                return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("TemplateRepoService.PathsEqual: " + ex.Message);
                return false;
            }
        }

        private static string SanitizeFileName(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            char[] invalid = Path.GetInvalidFileNameChars();
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            for (int i = 0; i < raw.Length; i++)
            {
                char c = raw[i];
                if (Array.IndexOf(invalid, c) >= 0) continue;
                if (c == '\r' || c == '\n' || c == '\t') continue;
                sb.Append(c);
            }
            return sb.ToString().Trim(' ', '.');
        }
    }
}
