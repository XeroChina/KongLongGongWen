using System;
using System.Drawing;
using System.Windows.Forms;
using 公文排版.Services;

namespace 公文排版
{
    /// <summary>
    /// Task C4 清洁定稿脱敏确认框：5 项复选框，默认勾选「另存为脱敏副本」。
    /// </summary>
    public class frmSanitizeOptions : Form
    {
        private readonly SanitizeOptions _options = new SanitizeOptions();

        private CheckBox chkDeleteComments;
        private CheckBox chkAcceptRevisions;
        private CheckBox chkRemoveHidden;
        private CheckBox chkClearMetadata;
        private CheckBox chkSaveCopy;
        private Button btnOk;
        private Button btnCancel;

        /// <summary>用户确认后的脱敏选项。</summary>
        public SanitizeOptions Options
        {
            get { return _options; }
        }

        public frmSanitizeOptions(bool selectAllDefaults)
        {
            BuildUi();
            if (selectAllDefaults)
            {
                chkDeleteComments.Checked = true;
                chkAcceptRevisions.Checked = true;
                chkRemoveHidden.Checked = true;
                chkClearMetadata.Checked = true;
                chkSaveCopy.Checked = true;
            }
        }

        private void BuildUi()
        {
            Label lblTip = new Label();
            lblTip.AutoSize = false;
            lblTip.Location = new Point(18, 14);
            lblTip.Size = new Size(420, 36);
            lblTip.Text = "勾选需要执行的清理项。默认另存为「原文件名_定稿脱敏」副本，原工作稿保持不变。";

            chkDeleteComments = new CheckBox();
            chkDeleteComments.Location = new Point(18, 58);
            chkDeleteComments.Size = new Size(420, 22);
            chkDeleteComments.Text = "删除全部批注";

            chkAcceptRevisions = new CheckBox();
            chkAcceptRevisions.Location = new Point(18, 84);
            chkAcceptRevisions.Size = new Size(420, 22);
            chkAcceptRevisions.Text = "接受全部修订并停止修订跟踪";

            chkRemoveHidden = new CheckBox();
            chkRemoveHidden.Location = new Point(18, 110);
            chkRemoveHidden.Size = new Size(420, 22);
            chkRemoveHidden.Text = "清除全部隐藏文字";

            chkClearMetadata = new CheckBox();
            chkClearMetadata.Location = new Point(18, 136);
            chkClearMetadata.Size = new Size(420, 22);
            chkClearMetadata.Text = "擦除文档元数据（作者、公司、标题等）";

            chkSaveCopy = new CheckBox();
            chkSaveCopy.Location = new Point(18, 162);
            chkSaveCopy.Size = new Size(420, 22);
            chkSaveCopy.Text = "另存为脱敏副本（推荐，不破坏原稿）";

            btnOk = new Button();
            btnOk.Text = "开始清理";
            btnOk.Location = new Point(228, 200);
            btnOk.Size = new Size(100, 30);
            btnOk.DialogResult = DialogResult.OK;
            btnOk.Click += btnOk_Click;

            btnCancel = new Button();
            btnCancel.Text = "取消";
            btnCancel.Location = new Point(338, 200);
            btnCancel.Size = new Size(100, 30);
            btnCancel.DialogResult = DialogResult.Cancel;

            this.Controls.Add(lblTip);
            this.Controls.Add(chkDeleteComments);
            this.Controls.Add(chkAcceptRevisions);
            this.Controls.Add(chkRemoveHidden);
            this.Controls.Add(chkClearMetadata);
            this.Controls.Add(chkSaveCopy);
            this.Controls.Add(btnOk);
            this.Controls.Add(btnCancel);

            this.AcceptButton = btnOk;
            this.CancelButton = btnCancel;
            this.ClientSize = new Size(456, 244);
            this.Font = new Font("Microsoft YaHei UI", 9F);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ShowInTaskbar = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Text = "清洁定稿脱敏";
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            _options.DeleteAllComments = chkDeleteComments.Checked;
            _options.AcceptAllRevisionsAndStopTracking = chkAcceptRevisions.Checked;
            _options.RemoveHiddenText = chkRemoveHidden.Checked;
            _options.ClearMetadata = chkClearMetadata.Checked;
            _options.SaveAsDesensitizedCopy = chkSaveCopy.Checked;

            if (!_options.DeleteAllComments && !_options.AcceptAllRevisionsAndStopTracking
                && !_options.RemoveHiddenText && !_options.ClearMetadata)
            {
                MessageBox.Show("请至少勾选一项清理内容。", "清洁定稿脱敏",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.DialogResult = DialogResult.None;
            }
        }
    }
}
