using System;
using System.Collections.Generic;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using 公文排版.Models;
using 公文排版.Services;

namespace 公文排版
{
    /// <summary>
    /// Task C1 可视化红头向导：编辑红头参数、管理常用单位预设，并可直接插入国标附件说明。
    /// </summary>
    public partial class frmRedHeaderWizard : Form
    {
        private readonly MSWord.Application _app;
        private readonly FormatPreset _preset;

        /// <summary>用户确认后的红头配置（点击“插入红头”后填充）。</summary>
        public RedHeaderConfig ResultConfig { get; private set; }

        public frmRedHeaderWizard(MSWord.Application app, FormatPreset preset)
        {
            InitializeComponent();
            _app = app;
            _preset = preset;

            cmbDocType.SelectedIndex = 0;
            cmbSecret.SelectedIndex = 0;
            cmbUrgency.SelectedIndex = 0;
            cmbLineType.SelectedIndex = 0;
            txtFont.Text = "方正小标宋简体";
            numSize.Value = 36;

            ToolTip tip = new ToolTip();
            tip.SetToolTip(txtSecretTerm, "保密期限，例如：10年");

            LoadUnitProfiles();
            UpdateDocCodePreview();
        }

        #region 单位预设

        private List<UnitProfile> UnitList
        {
            get { return PresetService.Current.GetStore().UnitProfiles; }
        }

        private void LoadUnitProfiles()
        {
            cmbUnit.Items.Clear();
            List<UnitProfile> list = UnitList;
            if (list == null) return;
            for (int i = 0; i < list.Count; i++)
            {
                if (list[i] != null && !string.IsNullOrWhiteSpace(list[i].OrgName))
                {
                    cmbUnit.Items.Add(list[i].OrgName);
                }
            }
            if (cmbUnit.Items.Count > 0) cmbUnit.SelectedIndex = 0;
        }

        private UnitProfile FindSelectedProfile()
        {
            if (cmbUnit.SelectedItem == null) return null;
            string org = cmbUnit.SelectedItem.ToString();
            List<UnitProfile> list = UnitList;
            if (list == null) return null;
            for (int i = 0; i < list.Count; i++)
            {
                if (list[i] != null && string.Equals(list[i].OrgName, org, StringComparison.Ordinal))
                {
                    return list[i];
                }
            }
            return null;
        }

        private void cmbUnit_SelectedIndexChanged(object sender, EventArgs e)
        {
            UnitProfile profile = FindSelectedProfile();
            if (profile == null) return;

            txtOrg.Text = profile.OrgName ?? string.Empty;
            txtOrg2.Text = profile.OrgNameLine2 ?? string.Empty;
            txtDocCode.Text = string.IsNullOrWhiteSpace(profile.DocCodePrefix) ? string.Empty : profile.DocCodePrefix + "〔" + DateTime.Now.Year + "〕1号";
            txtSigner.Text = profile.DefaultSigner ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(profile.DefaultHeaderFont)) txtFont.Text = profile.DefaultHeaderFont;
            if (profile.DefaultHeaderSizePt > 0f) numSize.Value = (decimal)profile.DefaultHeaderSizePt;

            if (!string.IsNullOrWhiteSpace(profile.RedLineStyle))
            {
                int idx = LineStyleToIndex(profile.RedLineStyle);
                if (idx >= 0 && idx < cmbLineType.Items.Count) cmbLineType.SelectedIndex = idx;
            }
        }

        private void btnSavePreset_Click(object sender, EventArgs e)
        {
            string org = txtOrg.Text.Trim();
            if (string.IsNullOrEmpty(org))
            {
                MessageBox.Show("请先填写发文机关名称，再保存为预设。", "保存单位预设",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            List<UnitProfile> list = UnitList;
            if (list == null)
            {
                list = new List<UnitProfile>();
                PresetService.Current.GetStore().UnitProfiles = list;
            }

            UnitProfile found = null;
            for (int i = 0; i < list.Count; i++)
            {
                if (list[i] != null && string.Equals(list[i].OrgName, org, StringComparison.Ordinal))
                {
                    found = list[i];
                    break;
                }
            }
            if (found == null)
            {
                found = new UnitProfile();
                found.Id = "unit-" + Guid.NewGuid().ToString("N").Substring(0, 8);
                list.Add(found);
            }

            found.OrgName = org;
            found.OrgNameLine2 = txtOrg2.Text.Trim();
            found.DocCodePrefix = ExtractDocCodePrefix(txtDocCode.Text);
            found.DefaultSigner = txtSigner.Text.Trim();
            found.DefaultHeaderFont = txtFont.Text.Trim();
            found.DefaultHeaderSizePt = (float)numSize.Value;
            found.RedLineStyle = IndexToLineStyle(cmbLineType.SelectedIndex);

            try
            {
                PresetService.Current.Save();
                LoadUnitProfiles();
                MessageBox.Show("已保存单位预设：" + org, "保存单位预设",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("保存预设失败：" + ex.Message, "保存单位预设",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void btnDeletePreset_Click(object sender, EventArgs e)
        {
            UnitProfile profile = FindSelectedProfile();
            if (profile == null) return;

            DialogResult dr = MessageBox.Show("确定删除单位预设「" + profile.OrgName + "」吗？", "删除单位预设",
                MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (dr != DialogResult.Yes) return;

            List<UnitProfile> list = UnitList;
            if (list == null) return;
            list.Remove(profile);
            try
            {
                PresetService.Current.Save();
                LoadUnitProfiles();
            }
            catch (Exception ex)
            {
                MessageBox.Show("删除预设失败：" + ex.Message, "删除单位预设",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        #endregion

        #region 表单逻辑

        private void cmbDocType_SelectedIndexChanged(object sender, EventArgs e)
        {
            bool isUpward = cmbDocType.SelectedItem != null &&
                string.Equals(cmbDocType.SelectedItem.ToString(), "上行文", StringComparison.Ordinal);
            txtSigner.Enabled = isUpward;
        }

        private void txtDocCode_TextChanged(object sender, EventArgs e)
        {
            UpdateDocCodePreview();
        }

        private void UpdateDocCodePreview()
        {
            string norm = RedHeaderService.NormalizeDocCode(txtDocCode.Text);
            lblDocCodePreview.Text = "预览：" + (string.IsNullOrEmpty(norm) ? "（空）" : norm);
        }

        private RedLineType SelectedLineType()
        {
            switch (cmbLineType.SelectedIndex)
            {
                case 0: return RedLineType.Standard;
                case 1: return RedLineType.Star;
                case 2: return RedLineType.Party;
                case 3: return RedLineType.EqualWidth;
                case 4: return RedLineType.TopThickBottomThin;
                case 5: return RedLineType.TopThinBottomThick;
                case 6: return RedLineType.BottomEdge;
                default: return RedLineType.Standard;
            }
        }

        private static int LineStyleToIndex(string style)
        {
            switch ((style ?? string.Empty).ToLowerInvariant())
            {
                case "standard": return 0;
                case "star": return 1;
                case "party": return 2;
                case "equal": return 3;
                case "topthickbottomthin": return 4;
                case "topthinbottomthick": return 5;
                case "bottomedge": return 6;
                default: return -1;
            }
        }

        private static string IndexToLineStyle(int index)
        {
            switch (index)
            {
                case 0: return "standard";
                case 1: return "star";
                case 2: return "party";
                case 3: return "equal";
                case 4: return "topthickbottomthin";
                case 5: return "topthinbottomthick";
                case 6: return "bottomedge";
                default: return "standard";
            }
        }

        private static string ExtractDocCodePrefix(string rawCode)
        {
            if (string.IsNullOrWhiteSpace(rawCode)) return string.Empty;
            string code = RedHeaderService.NormalizeDocCode(rawCode);
            int idx = code.IndexOf("〔");
            if (idx > 0) return code.Substring(0, idx);
            return code;
        }

        private RedHeaderConfig BuildConfig()
        {
            RedHeaderConfig config = new RedHeaderConfig();
            config.DocType = cmbDocType.SelectedItem == null ? "下行文" : cmbDocType.SelectedItem.ToString();
            config.CopyNumber = txtCopyNumber.Text.Trim();
            config.SecretLevel = cmbSecret.SelectedItem == null ? "无" : cmbSecret.SelectedItem.ToString();
            config.SecretTerm = txtSecretTerm.Text.Trim();
            config.Urgency = cmbUrgency.SelectedItem == null ? "无" : cmbUrgency.SelectedItem.ToString();
            config.OrgName = txtOrg.Text.Trim();
            config.OrgNameLine2 = txtOrg2.Text.Trim();
            config.DocCode = RedHeaderService.NormalizeDocCode(txtDocCode.Text);
            config.Signer = txtSigner.Text.Trim();
            config.HeaderFont = string.IsNullOrWhiteSpace(txtFont.Text) ? "方正小标宋简体" : txtFont.Text.Trim();
            config.HeaderSizePt = (float)numSize.Value;
            config.LineType = SelectedLineType();
            return config;
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtOrg.Text))
            {
                MessageBox.Show("请填写发文机关名称。", "插入红头",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.DialogResult = DialogResult.None;
                return;
            }
            ResultConfig = BuildConfig();
        }

        private void btnInsertAttachment_Click(object sender, EventArgs e)
        {
            string raw = txtAttachment.Text;
            if (string.IsNullOrWhiteSpace(raw))
            {
                MessageBox.Show("请先在文本框中填写附件名称，每行一项。", "插入附件说明",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string[] lines = raw.Split(new string[] { "\r\n", "\n", "\v" }, StringSplitOptions.None);
            List<string> items = new List<string>();
            for (int i = 0; i < lines.Length; i++)
            {
                if (!string.IsNullOrWhiteSpace(lines[i])) items.Add(lines[i].Trim());
            }
            if (items.Count == 0) return;

            try
            {
                RedHeaderService.InsertAttachmentNote(_app, items, _preset);
                MessageBox.Show("已插入 " + items.Count + " 项附件说明。", "插入附件说明",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtAttachment.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "插入附件说明时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        #endregion
    }
}
