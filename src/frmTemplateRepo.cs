using System;
using System.Collections.Generic;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Services;

namespace 公文排版
{
    /// <summary>
    /// Task C3 便携公文模板仓库窗体：绑定模板目录、列表展示、双击基于模板新建文档、当前文档存为模板。
    /// </summary>
    public partial class frmTemplateRepo : Form
    {
        private readonly MSWord.Application _app;
        private readonly List<TemplateItem> _items = new List<TemplateItem>();

        public frmTemplateRepo(MSWord.Application app)
        {
            InitializeComponent();
            _app = app;
            LoadFolderLabel();
            Reload();
        }

        private void LoadFolderLabel()
        {
            string folder = TemplateRepoService.GetTemplateFolder();
            lblFolder.Text = folder;
            lblFolder.Tag = folder;
        }

        private string CurrentFolder
        {
            get
            {
                object tag = lblFolder.Tag;
                string folder = tag as string;
                if (string.IsNullOrWhiteSpace(folder)) return TemplateRepoService.GetTemplateFolder();
                return folder;
            }
        }

        private void Reload()
        {
            _items.Clear();
            _items.AddRange(TemplateRepoService.ListTemplates(CurrentFolder));
            RefreshList();
        }

        private void RefreshList()
        {
            string keyword = txtSearch.Text == null ? string.Empty : txtSearch.Text.Trim();
            bool hasKeyword = keyword.Length > 0;

            lvTemplates.BeginUpdate();
            try
            {
                lvTemplates.Items.Clear();
                for (int i = 0; i < _items.Count; i++)
                {
                    TemplateItem item = _items[i];
                    if (item == null) continue;
                    if (hasKeyword && item.Name.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) < 0) continue;

                    ListViewItem lvItem = new ListViewItem(item.Name);
                    lvItem.SubItems.Add(item.Extension);
                    lvItem.SubItems.Add(item.LastWriteTime.ToString("yyyy-MM-dd HH:mm"));
                    lvItem.SubItems.Add(FormatSize(item.SizeBytes));
                    lvItem.Tag = item;
                    lvTemplates.Items.Add(lvItem);
                }
            }
            finally
            {
                lvTemplates.EndUpdate();
            }
            UpdateButtons();
        }

        private void UpdateButtons()
        {
            bool hasSelection = lvTemplates.SelectedItems.Count > 0;
            btnNewDoc.Enabled = hasSelection;
            btnDelete.Enabled = hasSelection;
            lblCount.Text = "共 " + lvTemplates.Items.Count + " 个模板";
        }

        private static string FormatSize(long bytes)
        {
            if (bytes < 1024) return bytes + " B";
            if (bytes < 1024 * 1024) return (bytes / 1024d).ToString("0.0") + " KB";
            return (bytes / (1024d * 1024d)).ToString("0.00") + " MB";
        }

        private TemplateItem GetSelectedTemplate()
        {
            if (lvTemplates.SelectedItems.Count == 0) return null;
            return lvTemplates.SelectedItems[0].Tag as TemplateItem;
        }

        private void txtSearch_TextChanged(object sender, EventArgs e)
        {
            RefreshList();
        }

        private void btnChangeFolder_Click(object sender, EventArgs e)
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "请选择公文模板存放目录";
                dlg.SelectedPath = CurrentFolder;
                if (dlg.ShowDialog() != DialogResult.OK) return;

                TemplateRepoService.SetTemplateFolder(dlg.SelectedPath);
                LoadFolderLabel();
                Reload();
            }
        }

        private void btnOpenFolder_Click(object sender, EventArgs e)
        {
            try
            {
                string folder = CurrentFolder;
                if (folder == null || folder.Length == 0) return;
                System.Diagnostics.Process.Start(folder);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "打开模板目录时出错", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnNewDoc_Click(object sender, EventArgs e)
        {
            CreateFromSelected();
        }

        private void lvTemplates_DoubleClick(object sender, EventArgs e)
        {
            CreateFromSelected();
        }

        private void CreateFromSelected()
        {
            TemplateItem item = GetSelectedTemplate();
            if (item == null)
            {
                MessageBox.Show("请先选中一个模板。", "基于模板新建公文",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                TemplateRepoService.CreateDocumentFromTemplate(_app, item.FullPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "基于模板新建公文时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnSaveAsTemplate_Click(object sender, EventArgs e)
        {
            string name = txtSaveName.Text.Trim();
            if (name.Length == 0)
            {
                MessageBox.Show("请先在右下角「存为模板名」中填写模板名称。", "当前文档存为模板",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                string saved = TemplateRepoService.SaveCurrentAsTemplate(_app, name);
                if (saved != null)
                {
                    txtSaveName.Text = string.Empty;
                    Reload();
                    MessageBox.Show("已保存模板：\r\n" + saved, "当前文档存为模板",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "当前文档存为模板时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnDelete_Click(object sender, EventArgs e)
        {
            TemplateItem item = GetSelectedTemplate();
            if (item == null) return;

            DialogResult dr = MessageBox.Show("确定从磁盘删除模板文件吗？\r\n" + item.FullPath, "删除选中模板",
                MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (dr != DialogResult.Yes) return;

            try
            {
                System.IO.File.Delete(item.FullPath);
                Reload();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "删除模板时出错", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            LoadFolderLabel();
            Reload();
        }

        private void btnClose_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void lvTemplates_SelectedIndexChanged(object sender, EventArgs e)
        {
            UpdateButtons();
        }
    }
}
