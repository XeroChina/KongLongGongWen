namespace 公文排版
{
    partial class frmBanjiWizard
    {
        private System.ComponentModel.IContainer components = null;

        private System.Windows.Forms.Label lblUnit;
        private System.Windows.Forms.ComboBox cmbUnit;
        private System.Windows.Forms.GroupBox grpForm;
        private System.Windows.Forms.Label lblMode;
        private System.Windows.Forms.ComboBox cmbMode;
        private System.Windows.Forms.Label lblCc;
        private System.Windows.Forms.TextBox txtCc;
        private System.Windows.Forms.Label lblPrintOrg;
        private System.Windows.Forms.TextBox txtPrintOrg;
        private System.Windows.Forms.Label lblPrintDate;
        private System.Windows.Forms.DateTimePicker dtpPrintDate;
        private System.Windows.Forms.CheckBox chkChineseDate;
        private System.Windows.Forms.CheckBox chkDuplex;
        private System.Windows.Forms.Button btnOk;
        private System.Windows.Forms.Button btnCancel;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        private void InitializeComponent()
        {
            this.lblUnit = new System.Windows.Forms.Label();
            this.cmbUnit = new System.Windows.Forms.ComboBox();
            this.grpForm = new System.Windows.Forms.GroupBox();
            this.lblMode = new System.Windows.Forms.Label();
            this.cmbMode = new System.Windows.Forms.ComboBox();
            this.lblCc = new System.Windows.Forms.Label();
            this.txtCc = new System.Windows.Forms.TextBox();
            this.lblPrintOrg = new System.Windows.Forms.Label();
            this.txtPrintOrg = new System.Windows.Forms.TextBox();
            this.lblPrintDate = new System.Windows.Forms.Label();
            this.dtpPrintDate = new System.Windows.Forms.DateTimePicker();
            this.chkChineseDate = new System.Windows.Forms.CheckBox();
            this.chkDuplex = new System.Windows.Forms.CheckBox();
            this.btnOk = new System.Windows.Forms.Button();
            this.btnCancel = new System.Windows.Forms.Button();
            this.grpForm.SuspendLayout();
            this.SuspendLayout();
            //
            // lblUnit
            //
            this.lblUnit.AutoSize = true;
            this.lblUnit.Location = new System.Drawing.Point(20, 22);
            this.lblUnit.Name = "lblUnit";
            this.lblUnit.Size = new System.Drawing.Size(80, 17);
            this.lblUnit.TabIndex = 0;
            this.lblUnit.Text = "常用单位预设";
            //
            // cmbUnit
            //
            this.cmbUnit.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbUnit.FormattingEnabled = true;
            this.cmbUnit.Location = new System.Drawing.Point(100, 18);
            this.cmbUnit.Name = "cmbUnit";
            this.cmbUnit.Size = new System.Drawing.Size(260, 25);
            this.cmbUnit.TabIndex = 1;
            this.cmbUnit.SelectedIndexChanged += new System.EventHandler(this.cmbUnit_SelectedIndexChanged);
            //
            // grpForm
            //
            this.grpForm.Controls.Add(this.lblMode);
            this.grpForm.Controls.Add(this.cmbMode);
            this.grpForm.Controls.Add(this.lblCc);
            this.grpForm.Controls.Add(this.txtCc);
            this.grpForm.Controls.Add(this.lblPrintOrg);
            this.grpForm.Controls.Add(this.txtPrintOrg);
            this.grpForm.Controls.Add(this.lblPrintDate);
            this.grpForm.Controls.Add(this.dtpPrintDate);
            this.grpForm.Controls.Add(this.chkChineseDate);
            this.grpForm.Controls.Add(this.chkDuplex);
            this.grpForm.Location = new System.Drawing.Point(20, 56);
            this.grpForm.Name = "grpForm";
            this.grpForm.Size = new System.Drawing.Size(512, 250);
            this.grpForm.TabIndex = 2;
            this.grpForm.TabStop = false;
            this.grpForm.Text = "版记参数";
            //
            // lblMode
            //
            this.lblMode.AutoSize = true;
            this.lblMode.Location = new System.Drawing.Point(14, 28);
            this.lblMode.Name = "lblMode";
            this.lblMode.Size = new System.Drawing.Size(60, 17);
            this.lblMode.TabIndex = 0;
            this.lblMode.Text = "版记行数";
            //
            // cmbMode
            //
            this.cmbMode.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbMode.FormattingEnabled = true;
            this.cmbMode.Items.AddRange(new object[] {
            "双行版记（含抄送）", "单行版记（仅印发）"});
            this.cmbMode.Location = new System.Drawing.Point(90, 25);
            this.cmbMode.Name = "cmbMode";
            this.cmbMode.Size = new System.Drawing.Size(200, 25);
            this.cmbMode.TabIndex = 1;
            this.cmbMode.SelectedIndexChanged += new System.EventHandler(this.cmbMode_SelectedIndexChanged);
            //
            // lblCc
            //
            this.lblCc.AutoSize = true;
            this.lblCc.Location = new System.Drawing.Point(14, 64);
            this.lblCc.Name = "lblCc";
            this.lblCc.Size = new System.Drawing.Size(60, 17);
            this.lblCc.TabIndex = 2;
            this.lblCc.Text = "抄送机关";
            //
            // txtCc
            //
            this.txtCc.Location = new System.Drawing.Point(90, 61);
            this.txtCc.Name = "txtCc";
            this.txtCc.Size = new System.Drawing.Size(400, 23);
            this.txtCc.TabIndex = 3;
            //
            // lblPrintOrg
            //
            this.lblPrintOrg.AutoSize = true;
            this.lblPrintOrg.Location = new System.Drawing.Point(14, 100);
            this.lblPrintOrg.Name = "lblPrintOrg";
            this.lblPrintOrg.Size = new System.Drawing.Size(60, 17);
            this.lblPrintOrg.TabIndex = 4;
            this.lblPrintOrg.Text = "印发机关";
            //
            // txtPrintOrg
            //
            this.txtPrintOrg.Location = new System.Drawing.Point(90, 97);
            this.txtPrintOrg.Name = "txtPrintOrg";
            this.txtPrintOrg.Size = new System.Drawing.Size(400, 23);
            this.txtPrintOrg.TabIndex = 5;
            //
            // lblPrintDate
            //
            this.lblPrintDate.AutoSize = true;
            this.lblPrintDate.Location = new System.Drawing.Point(14, 136);
            this.lblPrintDate.Name = "lblPrintDate";
            this.lblPrintDate.Size = new System.Drawing.Size(60, 17);
            this.lblPrintDate.TabIndex = 6;
            this.lblPrintDate.Text = "印发日期";
            //
            // dtpPrintDate
            //
            this.dtpPrintDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpPrintDate.CustomFormat = "yyyy年M月d日";
            this.dtpPrintDate.Location = new System.Drawing.Point(90, 133);
            this.dtpPrintDate.Name = "dtpPrintDate";
            this.dtpPrintDate.Size = new System.Drawing.Size(180, 23);
            this.dtpPrintDate.TabIndex = 7;
            //
            // chkChineseDate
            //
            this.chkChineseDate.AutoSize = true;
            this.chkChineseDate.Location = new System.Drawing.Point(17, 172);
            this.chkChineseDate.Name = "chkChineseDate";
            this.chkChineseDate.Size = new System.Drawing.Size(150, 21);
            this.chkChineseDate.TabIndex = 8;
            this.chkChineseDate.Text = "使用中文大写日期";
            this.chkChineseDate.UseVisualStyleBackColor = true;
            //
            // chkDuplex
            //
            this.chkDuplex.AutoSize = true;
            this.chkDuplex.Location = new System.Drawing.Point(17, 204);
            this.chkDuplex.Name = "chkDuplex";
            this.chkDuplex.Size = new System.Drawing.Size(300, 21);
            this.chkDuplex.TabIndex = 9;
            this.chkDuplex.Text = "双面打印模式（奇数末页补空白页落偶数页）";
            this.chkDuplex.UseVisualStyleBackColor = true;
            //
            // btnOk
            //
            this.btnOk.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnOk.DialogResult = System.Windows.Forms.DialogResult.OK;
            this.btnOk.FlatAppearance.BorderSize = 0;
            this.btnOk.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnOk.ForeColor = System.Drawing.Color.White;
            this.btnOk.Location = new System.Drawing.Point(290, 324);
            this.btnOk.Name = "btnOk";
            this.btnOk.Size = new System.Drawing.Size(124, 32);
            this.btnOk.TabIndex = 3;
            this.btnOk.Text = "生成并沉底版记";
            this.btnOk.UseVisualStyleBackColor = false;
            this.btnOk.Click += new System.EventHandler(this.btnOk_Click);
            //
            // btnCancel
            //
            this.btnCancel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;
            this.btnCancel.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnCancel.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnCancel.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnCancel.Location = new System.Drawing.Point(424, 324);
            this.btnCancel.Name = "btnCancel";
            this.btnCancel.Size = new System.Drawing.Size(108, 32);
            this.btnCancel.TabIndex = 4;
            this.btnCancel.Text = "取消";
            this.btnCancel.UseVisualStyleBackColor = false;
            //
            // frmBanjiWizard
            //
            this.AcceptButton = this.btnOk;
            this.AutoScaleDimensions = new System.Drawing.SizeF(96F, 96F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(248)))), ((int)(((byte)(249)))), ((int)(((byte)(250)))));
            this.CancelButton = this.btnCancel;
            this.ClientSize = new System.Drawing.Size(552, 376);
            this.Controls.Add(this.btnCancel);
            this.Controls.Add(this.btnOk);
            this.Controls.Add(this.grpForm);
            this.Controls.Add(this.cmbUnit);
            this.Controls.Add(this.lblUnit);
            this.Font = new System.Drawing.Font("Microsoft YaHei UI", 9F);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmBanjiWizard";
            this.ShowInTaskbar = false;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "可视化版记（沉底）";
            this.grpForm.ResumeLayout(false);
            this.grpForm.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        #endregion
    }
}
