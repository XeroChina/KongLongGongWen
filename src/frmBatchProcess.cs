using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Models;
using 公文排版.Services;

namespace 公文排版
{
    /// <summary>
    /// Task C5 文件夹级批量工具箱：文件列表、输出目录、进度日志与 5 种批处理模式。
    /// 批处理全部在独立 STA 后台线程 + 独立隐藏 Word 实例中执行（见 BatchProcessService）。
    /// </summary>
    public partial class frmBatchProcess : Form
    {
        private static readonly string[] ModeNames = new string[]
        {
            "批量转 PDF",
            "批量一键排版",
            "批量合并",
            "按页拆分",
            "智能重命名归档"
        };

        private readonly List<string> _files = new List<string>();
        private readonly FormatPreset _preset;
        private readonly Action<MSWord.Range, FontSpec, FormatPreset> _applyFontSpec;
        private System.Threading.CancellationTokenSource _cts;
        private bool _running;

        public frmBatchProcess(BatchTaskMode initialMode, FormatPreset preset,
            Action<MSWord.Range, FontSpec, FormatPreset> applyFontSpec)
        {
            InitializeComponent();
            _preset = preset;
            _applyFontSpec = applyFontSpec;

            cboMode.Items.AddRange(ModeNames);
            cboMode.SelectedIndex = (int)initialMode;
            cboMode.SelectedIndexChanged += cboMode_SelectedIndexChanged;
            UpdateModeUi();

            txtOutputDir.Text = ResolveDefaultOutputDirectory();
            RefreshFileList();
            AppendLog("已就绪。批量操作使用独立隐藏 Word 实例执行，不影响当前编辑文档。");
        }

        private BatchTaskMode CurrentMode
        {
            get { return (BatchTaskMode)cboMode.SelectedIndex; }
        }

        private void cboMode_SelectedIndexChanged(object sender, EventArgs e)
        {
            UpdateModeUi();
        }

        private void UpdateModeUi()
        {
            bool isPdf = CurrentMode == BatchTaskMode.BatchToPdf;
            chkTryOfd.Enabled = isPdf;
            if (!isPdf) chkTryOfd.Checked = false;

            txtOutputDir.Enabled = !_running;
        }

        private string ResolveDefaultOutputDirectory()
        {
            if (_files.Count > 0)
            {
                try { return Path.Combine(Path.GetDirectoryName(_files[0]) ?? string.Empty, "批量输出"); }
                catch { }
            }
            return string.Empty;
        }

        #region 文件列表

        private void btnAddFiles_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "选择待处理的 Word 文档";
                dlg.Multiselect = true;
                dlg.Filter = "Word 文档 (*.docx;*.doc)|*.docx;*.doc";
                if (dlg.ShowDialog(this) != DialogResult.OK) return;

                foreach (string file in dlg.FileNames) AddFile(file);
                if (txtOutputDir.Text.Length == 0) txtOutputDir.Text = ResolveDefaultOutputDirectory();
                RefreshFileList();
            }
        }

        private void btnAddFolder_Click(object sender, EventArgs e)
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择包含 Word 文档的文件夹（自动过滤 ~$ 临时文件）";
                if (dlg.ShowDialog(this) != DialogResult.OK) return;

                try
                {
                    string[] found = Directory.GetFiles(dlg.SelectedPath, "*.*", SearchOption.TopDirectoryOnly);
                    foreach (string file in found)
                    {
                        if (IsWordDocument(file)) AddFile(file);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "读取文件夹失败",
                        MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                }

                if (txtOutputDir.Text.Length == 0)
                {
                    txtOutputDir.Text = Path.Combine(dlg.SelectedPath, "批量输出");
                }
                RefreshFileList();
            }
        }

        private static bool IsWordDocument(string path)
        {
            string name = Path.GetFileName(path);
            if (name.StartsWith("~$", StringComparison.Ordinal)) return false;
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return ext == ".docx" || ext == ".doc";
        }

        private void AddFile(string path)
        {
            if (string.IsNullOrEmpty(path)) return;
            if (!File.Exists(path)) return;
            if (!IsWordDocument(path)) return;
            if (_files.Contains(path, StringComparer.OrdinalIgnoreCase)) return;
            _files.Add(path);
        }

        private void RefreshFileList()
        {
            lvFiles.BeginUpdate();
            try
            {
                lvFiles.Items.Clear();
                for (int i = 0; i < _files.Count; i++)
                {
                    string file = _files[i];
                    ListViewItem item = new ListViewItem(Path.GetFileName(file));
                    item.SubItems.Add(Path.GetDirectoryName(file) ?? string.Empty);
                    string sizeText = "-";
                    try
                    {
                        FileInfo info = new FileInfo(file);
                        if (info.Exists) sizeText = (info.Length / 1024) + " KB";
                    }
                    catch { }
                    item.SubItems.Add(sizeText);
                    lvFiles.Items.Add(item);
                }
            }
            finally
            {
                lvFiles.EndUpdate();
            }
            lblCount.Text = "已选 " + _files.Count + " 份";
        }

        private void btnMoveUp_Click(object sender, EventArgs e)
        {
            if (lvFiles.SelectedIndices.Count == 0) return;
            int index = lvFiles.SelectedIndices[0];
            if (index <= 0) return;

            string temp = _files[index];
            _files[index] = _files[index - 1];
            _files[index - 1] = temp;
            RefreshFileList();
            SelectRow(index - 1);
        }

        private void btnMoveDown_Click(object sender, EventArgs e)
        {
            if (lvFiles.SelectedIndices.Count == 0) return;
            int index = lvFiles.SelectedIndices[0];
            if (index >= _files.Count - 1) return;

            string temp = _files[index];
            _files[index] = _files[index + 1];
            _files[index + 1] = temp;
            RefreshFileList();
            SelectRow(index + 1);
        }

        private void SelectRow(int index)
        {
            if (index < 0 || index >= lvFiles.Items.Count) return;
            lvFiles.Items[index].Selected = true;
            lvFiles.Items[index].Focused = true;
            lvFiles.EnsureVisible(index);
        }

        private void btnRemove_Click(object sender, EventArgs e)
        {
            if (lvFiles.SelectedIndices.Count == 0) return;
            _files.RemoveAt(lvFiles.SelectedIndices[0]);
            RefreshFileList();
        }

        private void btnClear_Click(object sender, EventArgs e)
        {
            _files.Clear();
            RefreshFileList();
        }

        private void btnBrowseOutput_Click(object sender, EventArgs e)
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择输出目录";
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                txtOutputDir.Text = dlg.SelectedPath;
            }
        }

        #endregion

        #region 执行与取消

        private void btnStart_Click(object sender, EventArgs e)
        {
            if (_running) return;
            if (_files.Count == 0)
            {
                MessageBox.Show("请先添加待处理的 Word 文档。", "批量工具箱",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string outputDir = (txtOutputDir.Text ?? string.Empty).Trim();
            if (outputDir.Length == 0)
            {
                MessageBox.Show("请指定输出目录。", "批量工具箱",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            BatchTaskMode mode = CurrentMode;
            if (!ConfirmLimits(mode, _files.Count)) return;

            try
            {
                if (!Directory.Exists(outputDir)) Directory.CreateDirectory(outputDir);
            }
            catch (Exception ex)
            {
                MessageBox.Show("输出目录创建失败：" + ex.Message, "批量工具箱",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                return;
            }

            BatchRequest request = new BatchRequest();
            request.Mode = mode;
            request.Files.AddRange(_files);
            request.OutputDirectory = outputDir;
            request.Preset = _preset;
            request.FormatOptions = new AutoFormatOptions();
            request.ApplyFontSpecAction = _applyFontSpec;
            request.TryExportOfd = chkTryOfd.Checked && mode == BatchTaskMode.BatchToPdf;

            txtLog.Clear();
            progressBar.Minimum = 0;
            progressBar.Maximum = _files.Count;
            progressBar.Value = 0;
            AppendLog("开始执行：" + request.ModeName + "（共 " + _files.Count + " 份）");

            SetRunning(true);
            _cts = new System.Threading.CancellationTokenSource();

            BatchProcessService.RunBatchAsync(request, OnProgress, OnCompleted, _cts.Token);
        }

        private bool ConfirmLimits(BatchTaskMode mode, int count)
        {
            string tip = null;
            if (mode == BatchTaskMode.BatchMerge && count > BatchProcessService.MaxMergeCount)
            {
                tip = "批量合并超过 " + BatchProcessService.MaxMergeCount + " 份（当前 " + count
                    + " 份），可能占用大量内存并显著变慢，是否继续？";
            }
            else if (mode != BatchTaskMode.BatchMerge && count > BatchProcessService.MaxBatchCount)
            {
                tip = "单次批量超过 " + BatchProcessService.MaxBatchCount + " 份（当前 " + count
                    + " 份），处理时间可能较长，是否继续？";
            }

            if (tip == null) return true;
            return MessageBox.Show(tip, "批量性能提示",
                MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.Yes;
        }

        private void OnProgress(BatchProgress progress)
        {
            if (progress == null) return;
            if (IsDisposed) return;

            try
            {
                BeginInvoke(new Action<BatchProgress>(ApplyProgress), progress);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("frmBatchProcess.OnProgress: " + ex.Message);
            }
        }

        private void ApplyProgress(BatchProgress progress)
        {
            if (progress == null || IsDisposed) return;
            if (progress.IsLogOnly)
            {
                AppendLog(progress.Message);
                return;
            }

            progressBar.Value = Math.Min(progressBar.Maximum, Math.Max(progressBar.Minimum, progress.Current));
            lblStatus.Text = "正在处理 " + progress.Current + " / " + progress.Total + "：" + ShortName(progress.CurrentFile);
            AppendLog("[" + progress.Current + "/" + progress.Total + "] " + progress.Message);
        }

        private static string ShortName(string path)
        {
            if (string.IsNullOrEmpty(path)) return string.Empty;
            try { return Path.GetFileName(path); }
            catch { return path; }
        }

        private void OnCompleted(BatchSummary summary)
        {
            if (summary == null) return;
            if (IsDisposed) return;

            try
            {
                BeginInvoke(new Action<BatchSummary>(ApplyCompleted), summary);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("frmBatchProcess.OnCompleted: " + ex.Message);
            }
        }

        private void ApplyCompleted(BatchSummary summary)
        {
            if (summary == null || IsDisposed) return;

            progressBar.Value = progressBar.Maximum;
            AppendLog(summary.BuildSummary());
            lblStatus.Text = summary.Cancelled
                ? "已取消（成功 " + summary.Succeeded + " / 失败 " + summary.Failed + "）"
                : "已完成（成功 " + summary.Succeeded + " / 失败 " + summary.Failed + "）";
            SetRunning(false);

            MessageBox.Show(this, summary.BuildSummary(), "批量任务结束",
                MessageBoxButtons.OK,
                summary.Failed > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }

        private void SetRunning(bool running)
        {
            _running = running;
            btnStart.Enabled = !running;
            btnCancel.Enabled = running;
            cboMode.Enabled = !running;
            btnAddFiles.Enabled = !running;
            btnAddFolder.Enabled = !running;
            btnMoveUp.Enabled = !running;
            btnMoveDown.Enabled = !running;
            btnRemove.Enabled = !running;
            btnClear.Enabled = !running;
            btnBrowseOutput.Enabled = !running;
            btnClose.Enabled = !running;
            UpdateModeUi();
        }

        private void btnCancel_Click(object sender, EventArgs e)
        {
            if (_cts == null) return;
            try { _cts.Cancel(); }
            catch (Exception ex) { Debug.WriteLine("frmBatchProcess.Cancel: " + ex.Message); }
            AppendLog("已请求取消，将在当前文件处理完成后停止…");
        }

        private void btnOpenOutput_Click(object sender, EventArgs e)
        {
            string dir = (txtOutputDir.Text ?? string.Empty).Trim();
            if (dir.Length == 0) return;
            try
            {
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                Process.Start(dir);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "打开输出目录失败",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnClose_Click(object sender, EventArgs e)
        {
            if (_running)
            {
                MessageBox.Show("任务正在执行，请先取消任务。", "批量工具箱",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            Close();
        }

        private void frmBatchProcess_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (!_running) return;
            MessageBox.Show("任务正在执行，请先取消任务后再关闭。", "批量工具箱",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            e.Cancel = true;
        }

        #endregion

        private void AppendLog(string text)
        {
            if (string.IsNullOrEmpty(text)) return;
            if (txtLog.TextLength > 200000) txtLog.Clear();
            txtLog.AppendText("[" + DateTime.Now.ToString("HH:mm:ss") + "] " + text + Environment.NewLine);
            txtLog.SelectionStart = txtLog.TextLength;
            txtLog.ScrollToCaret();
        }
    }
}
