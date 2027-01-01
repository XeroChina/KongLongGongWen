using System;
using System.Collections.Generic;
using System.Windows.Forms;
using 公文排版.Models;
using 公文排版.Services;

namespace 公文排版
{
    /// <summary>
    /// Task C2 可视化版记窗体：编辑抄送/印发/日期，生成并沉底版记。
    /// </summary>
    public partial class frmBanjiWizard : Form
    {
        private readonly List<UnitProfile> _profiles = new List<UnitProfile>();

        /// <summary>确认后的版记配置。</summary>
        public BanjiConfig ResultConfig { get; private set; }

        public frmBanjiWizard()
        {
            InitializeComponent();

            cmbMode.SelectedIndex = 0;
            dtpPrintDate.Value = DateTime.Today;

            LoadUnitProfiles();
            UpdateCcEnabled();
        }

        private void LoadUnitProfiles()
        {
            cmbUnit.Items.Clear();
            _profiles.Clear();

            List<UnitProfile> list = PresetService.Current.GetStore().UnitProfiles;
            if (list != null)
            {
                for (int i = 0; i < list.Count; i++)
                {
                    UnitProfile p = list[i];
                    if (p == null) continue;
                    string name = string.IsNullOrWhiteSpace(p.OrgName) ? p.Id : p.OrgName;
                    cmbUnit.Items.Add(name);
                    _profiles.Add(p);
                }
            }

            if (cmbUnit.Items.Count > 0)
            {
                cmbUnit.SelectedIndex = 0;
            }
            else
            {
                txtPrintOrg.Text = string.Empty;
                txtCc.Text = string.Empty;
            }
        }

        private void cmbUnit_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbUnit.SelectedIndex < 0 || cmbUnit.SelectedIndex >= _profiles.Count) return;
            UnitProfile p = _profiles[cmbUnit.SelectedIndex];
            if (p == null) return;
            txtCc.Text = p.CcTargets ?? string.Empty;
            txtPrintOrg.Text = p.PrintOrg ?? string.Empty;
        }

        private void cmbMode_SelectedIndexChanged(object sender, EventArgs e)
        {
            UpdateCcEnabled();
        }

        private void UpdateCcEnabled()
        {
            bool doubleLine = cmbMode.SelectedIndex != 1;
            txtCc.Enabled = doubleLine;
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            BanjiConfig config = new BanjiConfig();
            config.DoubleLine = cmbMode.SelectedIndex != 1;
            config.CcTargets = txtCc.Text.Trim();
            config.PrintOrg = txtPrintOrg.Text.Trim();
            config.PrintDate = dtpPrintDate.Value.Date;
            config.UseChineseDate = chkChineseDate.Checked;
            config.DuplexEvenPage = chkDuplex.Checked;

            if (config.DoubleLine && config.CcTargets.Length == 0)
            {
                MessageBox.Show("双行版记请填写抄送机关；如需省略抄送，请选择单行版记。", "版记",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.DialogResult = DialogResult.None;
                return;
            }
            if (config.PrintOrg.Length == 0)
            {
                MessageBox.Show("请填写印发机关。", "版记",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.DialogResult = DialogResult.None;
                return;
            }

            ResultConfig = config;
        }

        /// <summary>供外部读取默认配置（测试/预览用）。</summary>
        public BanjiConfig BuildConfig()
        {
            BanjiConfig config = new BanjiConfig();
            config.DoubleLine = cmbMode.SelectedIndex != 1;
            config.CcTargets = txtCc.Text.Trim();
            config.PrintOrg = txtPrintOrg.Text.Trim();
            config.PrintDate = dtpPrintDate.Value.Date;
            config.UseChineseDate = chkChineseDate.Checked;
            config.DuplexEvenPage = chkDuplex.Checked;
            return config;
        }
    }
}
