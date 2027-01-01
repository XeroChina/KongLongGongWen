using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Models;
using 公文排版.Services;

namespace 公文排版
{
    /// <summary>
    /// Task C3 电子签章管理窗体：维护常用印章（明文图片 + 口令门禁），插入时按预设宽度浮于文字上方。
    /// 安全边界：此密码锁仅用于防误盖与防临时借用，印章图片仍为明文存储，不防物理拷贝原图。
    /// </summary>
    public partial class frmSealManager : Form
    {
        private readonly MSWord.Application _app;
        private readonly List<SealProfile> _seals = new List<SealProfile>();
        private SealProfile _current;
        private Image _previewImage;

        public frmSealManager(MSWord.Application app)
        {
            InitializeComponent();
            _app = app;
            LoadSeals();
            UpdateEditState();
        }

        private List<SealProfile> SealList
        {
            get
            {
                List<SealProfile> list = PresetService.Current.GetStore().SealProfiles;
                if (list == null)
                {
                    list = new List<SealProfile>();
                    PresetService.Current.GetStore().SealProfiles = list;
                }
                return list;
            }
        }

        #region 列表与选中

        private void LoadSeals()
        {
            _seals.Clear();
            List<SealProfile> list = SealList;
            for (int i = 0; i < list.Count; i++)
            {
                if (list[i] != null) _seals.Add(list[i]);
            }

            lvSeals.BeginUpdate();
            try
            {
                lvSeals.Items.Clear();
                for (int i = 0; i < _seals.Count; i++)
                {
                    SealProfile p = _seals[i];
                    ListViewItem item = new ListViewItem(string.IsNullOrWhiteSpace(p.Name) ? "(未命名)" : p.Name);
                    item.SubItems.Add(p.WidthMm > 0f ? p.WidthMm.ToString("0.0") : "42.0");
                    item.SubItems.Add(p.IsProtected ? "已设口令" : "未保护");
                    item.Tag = p;
                    lvSeals.Items.Add(item);
                }
            }
            finally
            {
                lvSeals.EndUpdate();
            }

            if (lvSeals.Items.Count > 0) lvSeals.Items[0].Selected = true;
            _current = _seals.Count > 0 ? _seals[0] : null;
            ShowProfileInEditor(_current);
            UpdateEditState();
        }

        private void lvSeals_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (lvSeals.SelectedItems.Count == 0)
            {
                _current = null;
                UpdateEditState();
                return;
            }
            _current = lvSeals.SelectedItems[0].Tag as SealProfile;
            ShowProfileInEditor(_current);
            UpdateEditState();
        }

        private void ShowProfileInEditor(SealProfile profile)
        {
            if (profile == null)
            {
                txtSealName.Text = string.Empty;
                txtImagePath.Text = string.Empty;
                numWidth.Value = 42m;
                lblProtection.Text = "保护状态：未设口令";
                btnClearPassword.Enabled = false;
                LoadPreview(null);
                return;
            }

            txtSealName.Text = profile.Name ?? string.Empty;
            string shown = profile.ImagePath ?? string.Empty;
            if (shown.Length > 0)
            {
                shown = PresetService.Current.ResolveUserPath(shown);
            }
            txtImagePath.Text = shown;
            numWidth.Value = (decimal)(profile.WidthMm > 0f ? profile.WidthMm : 42f);
            lblProtection.Text = profile.IsProtected ? "保护状态：已设口令" : "保护状态：未设口令";
            btnClearPassword.Enabled = profile.IsProtected;
            LoadPreview(shown);
        }

        private void LoadPreview(string path)
        {
            if (_previewImage != null)
            {
                _previewImage.Dispose();
                _previewImage = null;
            }
            picPreview.Image = null;

            if (string.IsNullOrWhiteSpace(path)) return;
            try
            {
                if (!File.Exists(path)) return;
                using (Image src = Image.FromFile(path))
                {
                    _previewImage = new Bitmap(src);
                }
                picPreview.Image = _previewImage;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("frmSealManager.LoadPreview: " + ex.Message);
            }
        }

        private void UpdateEditState()
        {
            bool hasCurrent = _current != null;
            grpEdit.Enabled = hasCurrent;
            btnSave.Enabled = hasCurrent;
            btnDelete.Enabled = hasCurrent;
            btnInsert.Enabled = hasCurrent;
        }

        #endregion

        #region 图片路径

        private void txtImagePath_Leave(object sender, EventArgs e)
        {
            LoadPreview(txtImagePath.Text.Trim());
        }

        private void btnCopyToPortable_Click(object sender, EventArgs e)
        {
            string source = txtImagePath.Text.Trim();
            if (source.Length == 0)
            {
                MessageBox.Show("请先填写印章图片路径。", "复制到便携目录",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (!File.Exists(source))
            {
                MessageBox.Show("未找到印章图片：\r\n" + source, "复制到便携目录",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                return;
            }

            try
            {
                string sealDir = Path.Combine(PresetService.Current.DataRootDirectory, "Seals");
                if (!Directory.Exists(sealDir)) Directory.CreateDirectory(sealDir);

                string fileName = Path.GetFileName(source);
                string target = Path.Combine(sealDir, fileName);
                int index = 1;
                while (File.Exists(target) && !PathsEqual(target, source))
                {
                    index++;
                    target = Path.Combine(sealDir, Path.GetFileNameWithoutExtension(fileName) + "_" + index + Path.GetExtension(fileName));
                }

                if (!PathsEqual(target, source))
                {
                    File.Copy(source, target, true);
                }

                string stored = PresetService.Current.ToPortableRelativePath(target);
                txtImagePath.Text = stored;
                LoadPreview(stored.Length > 0 ? PresetService.Current.ResolveUserPath(stored) : stored);
                MessageBox.Show("已复制到便携目录：\r\n" + target, "复制到便携目录",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "复制到便携目录时出错", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private static bool PathsEqual(string a, string b)
        {
            try
            {
                return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("frmSealManager.PathsEqual: " + ex.Message);
                return false;
            }
        }

        #endregion

        #region 口令

        private void btnSetPassword_Click(object sender, EventArgs e)
        {
            if (_current == null) return;

            string first = AskPassword("设置印章口令", "请输入新的印章口令：");
            if (first == null) return;
            if (first.Length == 0)
            {
                MessageBox.Show("口令不能为空。", "设置印章口令",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string second = AskPassword("确认印章口令", "请再次输入新的印章口令：");
            if (second == null) return;
            if (!string.Equals(first, second, StringComparison.Ordinal))
            {
                MessageBox.Show("两次输入的口令不一致，未设置。", "设置印章口令",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SealManagerService.SetSealPassword(_current, first);
            PresetService.Current.Save();
            lblProtection.Text = "保护状态：已设口令";
            btnClearPassword.Enabled = true;
            ReloadPreservingSelection();
            MessageBox.Show("印章口令已设置（PBKDF2-SHA256 + 随机盐存储，配置文件不含明文口令）。", "设置印章口令",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void btnClearPassword_Click(object sender, EventArgs e)
        {
            if (_current == null) return;
            if (!_current.IsProtected)
            {
                MessageBox.Show("该印章未设置口令。", "清除印章口令",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DialogResult dr = MessageBox.Show("确定清除该印章的口令保护吗？", "清除印章口令",
                MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (dr != DialogResult.Yes) return;

            SealManagerService.ClearSealPassword(_current);
            PresetService.Current.Save();
            lblProtection.Text = "保护状态：未设口令";
            btnClearPassword.Enabled = false;
            ReloadPreservingSelection();
        }

        /// <summary>弹出独立口令输入框（掩码显示），取消返回 null。</summary>
        private string AskPassword(string title, string prompt)
        {
            using (frmSealPassword dlg = new frmSealPassword(title, prompt))
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return null;
                return dlg.Password;
            }
        }

        #endregion

        #region 增删改与插入

        private void btnAdd_Click(object sender, EventArgs e)
        {
            SealProfile profile = new SealProfile();
            profile.Id = "seal-" + Guid.NewGuid().ToString("N");
            profile.Name = "新印章" + (SealList.Count + 1);
            profile.ImagePath = string.Empty;
            profile.WidthMm = 42f;
            SealManagerService.ClearSealPassword(profile);

            SealList.Add(profile);
            PresetService.Current.Save();
            ReloadPreservingSelection(profile);
        }

        private void btnSave_Click(object sender, EventArgs e)
        {
            if (_current == null) return;

            string name = txtSealName.Text.Trim();
            if (name.Length == 0)
            {
                MessageBox.Show("请填写印章名称。", "保存印章修改",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string rawPath = txtImagePath.Text.Trim();
            string stored = rawPath;
            if (rawPath.Length > 0)
            {
                try
                {
                    stored = PresetService.Current.ToPortableRelativePath(Path.GetFullPath(rawPath));
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine("frmSealManager.btnSave path: " + ex.Message);
                }
            }

            _current.Name = name;
            _current.ImagePath = stored;
            _current.WidthMm = (float)numWidth.Value;

            PresetService.Current.Save();
            ReloadPreservingSelection();
        }

        private void btnDelete_Click(object sender, EventArgs e)
        {
            if (_current == null) return;

            DialogResult dr = MessageBox.Show("确定删除该印章配置吗？（不会删除磁盘上的图片文件）", "删除印章",
                MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (dr != DialogResult.Yes) return;

            SealList.Remove(_current);
            _current = null;
            PresetService.Current.Save();
            ReloadPreservingSelection();
        }

        private void btnInsert_Click(object sender, EventArgs e)
        {
            if (_current == null) return;

            string inputPassword = null;
            if (_current.IsProtected)
            {
                string ask = AskPassword("输入印章口令", "该印章已启用口令保护，请输入口令：");
                if (ask == null) return;
                inputPassword = ask;
            }

            try
            {
                SealManagerService.InsertSeal(_app, _current, inputPassword);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "插入选中印章时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void ReloadPreservingSelection(SealProfile target = null)
        {
            int index = 0;
            if (target != null)
            {
                for (int i = 0; i < _seals.Count; i++)
                {
                    if (ReferenceEquals(_seals[i], target)) index = i;
                }
            }

            LoadSeals();
            if (target != null)
            {
                for (int i = 0; i < _seals.Count; i++)
                {
                    if (ReferenceEquals(_seals[i], target))
                    {
                        if (i < lvSeals.Items.Count) lvSeals.Items[i].Selected = true;
                        break;
                    }
                }
            }
            else if (index < lvSeals.Items.Count)
            {
                lvSeals.Items[index].Selected = true;
            }
            else if (lvSeals.Items.Count > 0)
            {
                lvSeals.Items[0].Selected = true;
            }
            UpdateEditState();
        }

        #endregion

        private void btnClose_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            if (_previewImage != null)
            {
                _previewImage.Dispose();
                _previewImage = null;
            }
            base.OnFormClosed(e);
        }
    }

    /// <summary>独立口令输入框：密码明文掩码显示（UseSystemPasswordChar = true）。</summary>
    public class frmSealPassword : Form
    {
        private readonly string _prompt;
        private TextBox txtPassword;

        /// <summary>用户输入的口令。</summary>
        public string Password { get; private set; }

        public frmSealPassword(string title, string prompt)
        {
            _prompt = prompt ?? string.Empty;
            BuildUi(title);
        }

        private void BuildUi(string title)
        {
            Label lbl = new Label();
            lbl.AutoSize = false;
            lbl.Location = new Point(18, 16);
            lbl.Size = new Size(400, 34);
            lbl.Text = _prompt;

            txtPassword = new TextBox();
            txtPassword.Location = new Point(18, 56);
            txtPassword.Size = new Size(400, 23);
            txtPassword.UseSystemPasswordChar = true;

            Button btnOk = new Button();
            btnOk.Text = "确定";
            btnOk.Location = new Point(216, 96);
            btnOk.Size = new Size(96, 30);
            btnOk.DialogResult = DialogResult.OK;

            Button btnCancel = new Button();
            btnCancel.Text = "取消";
            btnCancel.Location = new Point(322, 96);
            btnCancel.Size = new Size(96, 30);
            btnCancel.DialogResult = DialogResult.Cancel;

            this.Controls.Add(lbl);
            this.Controls.Add(txtPassword);
            this.Controls.Add(btnOk);
            this.Controls.Add(btnCancel);

            this.AcceptButton = btnOk;
            this.CancelButton = btnCancel;
            this.ClientSize = new Size(440, 142);
            this.Font = new Font("Microsoft YaHei UI", 9F);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ShowInTaskbar = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Text = title;

            this.Shown += delegate { txtPassword.Focus(); };
            btnOk.Click += delegate { Password = txtPassword.Text ?? string.Empty; };
        }
    }
}
