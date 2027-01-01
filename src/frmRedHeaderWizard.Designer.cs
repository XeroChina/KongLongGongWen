namespace 公文排版
{
    partial class frmRedHeaderWizard
    {
        private System.ComponentModel.IContainer components = null;

        private System.Windows.Forms.Label lblUnit;
        private System.Windows.Forms.ComboBox cmbUnit;
        private System.Windows.Forms.Button btnSavePreset;
        private System.Windows.Forms.Button btnDeletePreset;
        private System.Windows.Forms.GroupBox grpForm;
        private System.Windows.Forms.Label lblDocType;
        private System.Windows.Forms.ComboBox cmbDocType;
        private System.Windows.Forms.Label lblCopyNumber;
        private System.Windows.Forms.TextBox txtCopyNumber;
        private System.Windows.Forms.Label lblSecret;
        private System.Windows.Forms.ComboBox cmbSecret;
        private System.Windows.Forms.TextBox txtSecretTerm;
        private System.Windows.Forms.Label lblUrgency;
        private System.Windows.Forms.ComboBox cmbUrgency;
        private System.Windows.Forms.Label lblOrg;
        private System.Windows.Forms.TextBox txtOrg;
        private System.Windows.Forms.Label lblOrg2;
        private System.Windows.Forms.TextBox txtOrg2;
        private System.Windows.Forms.Label lblDocCode;
        private System.Windows.Forms.TextBox txtDocCode;
        private System.Windows.Forms.Label lblDocCodePreview;
        private System.Windows.Forms.Label lblSigner;
        private System.Windows.Forms.TextBox txtSigner;
        private System.Windows.Forms.Label lblFont;
        private System.Windows.Forms.TextBox txtFont;
        private System.Windows.Forms.Label lblSize;
        private System.Windows.Forms.NumericUpDown numSize;
        private System.Windows.Forms.Label lblLineType;
        private System.Windows.Forms.ComboBox cmbLineType;
        private System.Windows.Forms.Button btnOk;
        private System.Windows.Forms.Button btnCancel;
        private System.Windows.Forms.GroupBox grpAttachment;
        private System.Windows.Forms.Label lblAttachInfo;
        private System.Windows.Forms.TextBox txtAttachment;
        private System.Windows.Forms.Button btnInsertAttachment;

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
            this.btnSavePreset = new System.Windows.Forms.Button();
            this.btnDeletePreset = new System.Windows.Forms.Button();
            this.grpForm = new System.Windows.Forms.GroupBox();
            this.lblDocType = new System.Windows.Forms.Label();
            this.cmbDocType = new System.Windows.Forms.ComboBox();
            this.lblCopyNumber = new System.Windows.Forms.Label();
            this.txtCopyNumber = new System.Windows.Forms.TextBox();
            this.lblSecret = new System.Windows.Forms.Label();
            this.cmbSecret = new System.Windows.Forms.ComboBox();
            this.txtSecretTerm = new System.Windows.Forms.TextBox();
            this.lblUrgency = new System.Windows.Forms.Label();
            this.cmbUrgency = new System.Windows.Forms.ComboBox();
            this.lblOrg = new System.Windows.Forms.Label();
            this.txtOrg = new System.Windows.Forms.TextBox();
            this.lblOrg2 = new System.Windows.Forms.Label();
            this.txtOrg2 = new System.Windows.Forms.TextBox();
            this.lblDocCode = new System.Windows.Forms.Label();
            this.txtDocCode = new System.Windows.Forms.TextBox();
            this.lblDocCodePreview = new System.Windows.Forms.Label();
            this.lblSigner = new System.Windows.Forms.Label();
            this.txtSigner = new System.Windows.Forms.TextBox();
            this.lblFont = new System.Windows.Forms.Label();
            this.txtFont = new System.Windows.Forms.TextBox();
            this.lblSize = new System.Windows.Forms.Label();
            this.numSize = new System.Windows.Forms.NumericUpDown();
            this.lblLineType = new System.Windows.Forms.Label();
            this.cmbLineType = new System.Windows.Forms.ComboBox();
            this.btnOk = new System.Windows.Forms.Button();
            this.btnCancel = new System.Windows.Forms.Button();
            this.grpAttachment = new System.Windows.Forms.GroupBox();
            this.lblAttachInfo = new System.Windows.Forms.Label();
            this.txtAttachment = new System.Windows.Forms.TextBox();
            this.btnInsertAttachment = new System.Windows.Forms.Button();
            this.grpForm.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.numSize)).BeginInit();
            this.grpAttachment.SuspendLayout();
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
            this.cmbUnit.Size = new System.Drawing.Size(220, 25);
            this.cmbUnit.TabIndex = 1;
            this.cmbUnit.SelectedIndexChanged += new System.EventHandler(this.cmbUnit_SelectedIndexChanged);
            //
            // btnSavePreset
            //
            this.btnSavePreset.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnSavePreset.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnSavePreset.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnSavePreset.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnSavePreset.Location = new System.Drawing.Point(332, 17);
            this.btnSavePreset.Name = "btnSavePreset";
            this.btnSavePreset.Size = new System.Drawing.Size(100, 27);
            this.btnSavePreset.TabIndex = 2;
            this.btnSavePreset.Text = "保存当前为预设";
            this.btnSavePreset.UseVisualStyleBackColor = false;
            this.btnSavePreset.Click += new System.EventHandler(this.btnSavePreset_Click);
            //
            // btnDeletePreset
            //
            this.btnDeletePreset.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnDeletePreset.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnDeletePreset.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnDeletePreset.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnDeletePreset.Location = new System.Drawing.Point(440, 17);
            this.btnDeletePreset.Name = "btnDeletePreset";
            this.btnDeletePreset.Size = new System.Drawing.Size(88, 27);
            this.btnDeletePreset.TabIndex = 3;
            this.btnDeletePreset.Text = "删除预设";
            this.btnDeletePreset.UseVisualStyleBackColor = false;
            this.btnDeletePreset.Click += new System.EventHandler(this.btnDeletePreset_Click);
            //
            // grpForm
            //
            this.grpForm.Controls.Add(this.lblDocType);
            this.grpForm.Controls.Add(this.cmbDocType);
            this.grpForm.Controls.Add(this.lblCopyNumber);
            this.grpForm.Controls.Add(this.txtCopyNumber);
            this.grpForm.Controls.Add(this.lblSecret);
            this.grpForm.Controls.Add(this.cmbSecret);
            this.grpForm.Controls.Add(this.txtSecretTerm);
            this.grpForm.Controls.Add(this.lblUrgency);
            this.grpForm.Controls.Add(this.cmbUrgency);
            this.grpForm.Controls.Add(this.lblOrg);
            this.grpForm.Controls.Add(this.txtOrg);
            this.grpForm.Controls.Add(this.lblOrg2);
            this.grpForm.Controls.Add(this.txtOrg2);
            this.grpForm.Controls.Add(this.lblDocCode);
            this.grpForm.Controls.Add(this.txtDocCode);
            this.grpForm.Controls.Add(this.lblDocCodePreview);
            this.grpForm.Controls.Add(this.lblSigner);
            this.grpForm.Controls.Add(this.txtSigner);
            this.grpForm.Controls.Add(this.lblFont);
            this.grpForm.Controls.Add(this.txtFont);
            this.grpForm.Controls.Add(this.lblSize);
            this.grpForm.Controls.Add(this.numSize);
            this.grpForm.Controls.Add(this.lblLineType);
            this.grpForm.Controls.Add(this.cmbLineType);
            this.grpForm.Location = new System.Drawing.Point(20, 56);
            this.grpForm.Name = "grpForm";
            this.grpForm.Size = new System.Drawing.Size(512, 280);
            this.grpForm.TabIndex = 4;
            this.grpForm.TabStop = false;
            this.grpForm.Text = "红头参数";
            //
            // lblDocType
            //
            this.lblDocType.AutoSize = true;
            this.lblDocType.Location = new System.Drawing.Point(14, 28);
            this.lblDocType.Name = "lblDocType";
            this.lblDocType.Size = new System.Drawing.Size(44, 17);
            this.lblDocType.TabIndex = 0;
            this.lblDocType.Text = "文种";
            //
            // cmbDocType
            //
            this.cmbDocType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbDocType.FormattingEnabled = true;
            this.cmbDocType.Items.AddRange(new object[] {
            "下行文", "上行文", "平行文", "便函"});
            this.cmbDocType.Location = new System.Drawing.Point(70, 25);
            this.cmbDocType.Name = "cmbDocType";
            this.cmbDocType.Size = new System.Drawing.Size(120, 25);
            this.cmbDocType.TabIndex = 1;
            this.cmbDocType.SelectedIndexChanged += new System.EventHandler(this.cmbDocType_SelectedIndexChanged);
            //
            // lblCopyNumber
            //
            this.lblCopyNumber.AutoSize = true;
            this.lblCopyNumber.Location = new System.Drawing.Point(214, 28);
            this.lblCopyNumber.Name = "lblCopyNumber";
            this.lblCopyNumber.Size = new System.Drawing.Size(44, 17);
            this.lblCopyNumber.TabIndex = 2;
            this.lblCopyNumber.Text = "份号";
            //
            // txtCopyNumber
            //
            this.txtCopyNumber.Location = new System.Drawing.Point(264, 25);
            this.txtCopyNumber.Name = "txtCopyNumber";
            this.txtCopyNumber.Size = new System.Drawing.Size(100, 23);
            this.txtCopyNumber.TabIndex = 3;
            //
            // lblSecret
            //
            this.lblSecret.AutoSize = true;
            this.lblSecret.Location = new System.Drawing.Point(14, 62);
            this.lblSecret.Name = "lblSecret";
            this.lblSecret.Size = new System.Drawing.Size(44, 17);
            this.lblSecret.TabIndex = 4;
            this.lblSecret.Text = "密级";
            //
            // cmbSecret
            //
            this.cmbSecret.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbSecret.FormattingEnabled = true;
            this.cmbSecret.Items.AddRange(new object[] {
            "无", "秘密", "机密", "绝密"});
            this.cmbSecret.Location = new System.Drawing.Point(70, 59);
            this.cmbSecret.Name = "cmbSecret";
            this.cmbSecret.Size = new System.Drawing.Size(100, 25);
            this.cmbSecret.TabIndex = 5;
            //
            // txtSecretTerm
            //
            this.txtSecretTerm.Location = new System.Drawing.Point(176, 60);
            this.txtSecretTerm.Name = "txtSecretTerm";
            this.txtSecretTerm.Size = new System.Drawing.Size(80, 23);
            this.txtSecretTerm.TabIndex = 6;
            //
            // lblUrgency
            //
            this.lblUrgency.AutoSize = true;
            this.lblUrgency.Location = new System.Drawing.Point(270, 62);
            this.lblUrgency.Name = "lblUrgency";
            this.lblUrgency.Size = new System.Drawing.Size(44, 17);
            this.lblUrgency.TabIndex = 7;
            this.lblUrgency.Text = "紧急";
            //
            // cmbUrgency
            //
            this.cmbUrgency.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbUrgency.FormattingEnabled = true;
            this.cmbUrgency.Items.AddRange(new object[] {
            "无", "特急", "加急"});
            this.cmbUrgency.Location = new System.Drawing.Point(320, 59);
            this.cmbUrgency.Name = "cmbUrgency";
            this.cmbUrgency.Size = new System.Drawing.Size(90, 25);
            this.cmbUrgency.TabIndex = 8;
            //
            // lblOrg
            //
            this.lblOrg.AutoSize = true;
            this.lblOrg.Location = new System.Drawing.Point(14, 96);
            this.lblOrg.Name = "lblOrg";
            this.lblOrg.Size = new System.Drawing.Size(60, 17);
            this.lblOrg.TabIndex = 9;
            this.lblOrg.Text = "发文机关";
            //
            // txtOrg
            //
            this.txtOrg.Location = new System.Drawing.Point(70, 93);
            this.txtOrg.Name = "txtOrg";
            this.txtOrg.Size = new System.Drawing.Size(420, 23);
            this.txtOrg.TabIndex = 10;
            //
            // lblOrg2
            //
            this.lblOrg2.AutoSize = true;
            this.lblOrg2.Location = new System.Drawing.Point(14, 128);
            this.lblOrg2.Name = "lblOrg2";
            this.lblOrg2.Size = new System.Drawing.Size(60, 17);
            this.lblOrg2.TabIndex = 11;
            this.lblOrg2.Text = "第二行";
            //
            // txtOrg2
            //
            this.txtOrg2.Location = new System.Drawing.Point(70, 125);
            this.txtOrg2.Name = "txtOrg2";
            this.txtOrg2.Size = new System.Drawing.Size(420, 23);
            this.txtOrg2.TabIndex = 12;
            //
            // lblDocCode
            //
            this.lblDocCode.AutoSize = true;
            this.lblDocCode.Location = new System.Drawing.Point(14, 160);
            this.lblDocCode.Name = "lblDocCode";
            this.lblDocCode.Size = new System.Drawing.Size(60, 17);
            this.lblDocCode.TabIndex = 13;
            this.lblDocCode.Text = "发文字号";
            //
            // txtDocCode
            //
            this.txtDocCode.Location = new System.Drawing.Point(70, 157);
            this.txtDocCode.Name = "txtDocCode";
            this.txtDocCode.Size = new System.Drawing.Size(200, 23);
            this.txtDocCode.TabIndex = 14;
            this.txtDocCode.TextChanged += new System.EventHandler(this.txtDocCode_TextChanged);
            //
            // lblDocCodePreview
            //
            this.lblDocCodePreview.AutoSize = true;
            this.lblDocCodePreview.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(95)))), ((int)(((byte)(99)))), ((int)(((byte)(104)))));
            this.lblDocCodePreview.Location = new System.Drawing.Point(278, 160);
            this.lblDocCodePreview.Name = "lblDocCodePreview";
            this.lblDocCodePreview.Size = new System.Drawing.Size(120, 17);
            this.lblDocCodePreview.TabIndex = 15;
            this.lblDocCodePreview.Text = "预览：";
            //
            // lblSigner
            //
            this.lblSigner.AutoSize = true;
            this.lblSigner.Location = new System.Drawing.Point(14, 192);
            this.lblSigner.Name = "lblSigner";
            this.lblSigner.Size = new System.Drawing.Size(60, 17);
            this.lblSigner.TabIndex = 16;
            this.lblSigner.Text = "签发人";
            //
            // txtSigner
            //
            this.txtSigner.Location = new System.Drawing.Point(70, 189);
            this.txtSigner.Name = "txtSigner";
            this.txtSigner.Size = new System.Drawing.Size(200, 23);
            this.txtSigner.TabIndex = 17;
            //
            // lblFont
            //
            this.lblFont.AutoSize = true;
            this.lblFont.Location = new System.Drawing.Point(14, 224);
            this.lblFont.Name = "lblFont";
            this.lblFont.Size = new System.Drawing.Size(60, 17);
            this.lblFont.TabIndex = 18;
            this.lblFont.Text = "红头字体";
            //
            // txtFont
            //
            this.txtFont.Location = new System.Drawing.Point(70, 221);
            this.txtFont.Name = "txtFont";
            this.txtFont.Size = new System.Drawing.Size(220, 23);
            this.txtFont.TabIndex = 19;
            //
            // lblSize
            //
            this.lblSize.AutoSize = true;
            this.lblSize.Location = new System.Drawing.Point(300, 224);
            this.lblSize.Name = "lblSize";
            this.lblSize.Size = new System.Drawing.Size(44, 17);
            this.lblSize.TabIndex = 20;
            this.lblSize.Text = "字号";
            //
            // numSize
            //
            this.numSize.Location = new System.Drawing.Point(350, 222);
            this.numSize.Maximum = new decimal(new int[] {
            72,
            0,
            0,
            0});
            this.numSize.Minimum = new decimal(new int[] {
            14,
            0,
            0,
            0});
            this.numSize.Name = "numSize";
            this.numSize.Size = new System.Drawing.Size(80, 23);
            this.numSize.TabIndex = 21;
            this.numSize.Value = new decimal(new int[] {
            36,
            0,
            0,
            0});
            //
            // lblLineType
            //
            this.lblLineType.AutoSize = true;
            this.lblLineType.Location = new System.Drawing.Point(14, 256);
            this.lblLineType.Name = "lblLineType";
            this.lblLineType.Size = new System.Drawing.Size(60, 17);
            this.lblLineType.TabIndex = 22;
            this.lblLineType.Text = "函线样式";
            //
            // cmbLineType
            //
            this.cmbLineType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbLineType.FormattingEnabled = true;
            this.cmbLineType.Items.AddRange(new object[] {
            "普通红线", "五角星函线", "党发函线", "等宽函线", "上文武线", "下文武线", "下沿函线"});
            this.cmbLineType.Location = new System.Drawing.Point(70, 253);
            this.cmbLineType.Name = "cmbLineType";
            this.cmbLineType.Size = new System.Drawing.Size(220, 25);
            this.cmbLineType.TabIndex = 23;
            //
            // btnOk
            //
            this.btnOk.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnOk.DialogResult = System.Windows.Forms.DialogResult.OK;
            this.btnOk.FlatAppearance.BorderSize = 0;
            this.btnOk.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnOk.ForeColor = System.Drawing.Color.White;
            this.btnOk.Location = new System.Drawing.Point(306, 500);
            this.btnOk.Name = "btnOk";
            this.btnOk.Size = new System.Drawing.Size(108, 32);
            this.btnOk.TabIndex = 5;
            this.btnOk.Text = "插入红头";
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
            this.btnCancel.Location = new System.Drawing.Point(422, 500);
            this.btnCancel.Name = "btnCancel";
            this.btnCancel.Size = new System.Drawing.Size(108, 32);
            this.btnCancel.TabIndex = 6;
            this.btnCancel.Text = "取消";
            this.btnCancel.UseVisualStyleBackColor = false;
            //
            // grpAttachment
            //
            this.grpAttachment.Controls.Add(this.lblAttachInfo);
            this.grpAttachment.Controls.Add(this.txtAttachment);
            this.grpAttachment.Controls.Add(this.btnInsertAttachment);
            this.grpAttachment.Location = new System.Drawing.Point(20, 346);
            this.grpAttachment.Name = "grpAttachment";
            this.grpAttachment.Size = new System.Drawing.Size(512, 140);
            this.grpAttachment.TabIndex = 7;
            this.grpAttachment.TabStop = false;
            this.grpAttachment.Text = "国标附件说明（每行一项，确定即插入）";
            //
            // lblAttachInfo
            //
            this.lblAttachInfo.AutoSize = true;
            this.lblAttachInfo.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(95)))), ((int)(((byte)(99)))), ((int)(((byte)(104)))));
            this.lblAttachInfo.Location = new System.Drawing.Point(14, 22);
            this.lblAttachInfo.Name = "lblAttachInfo";
            this.lblAttachInfo.Size = new System.Drawing.Size(280, 17);
            this.lblAttachInfo.TabIndex = 0;
            this.lblAttachInfo.Text = "按 GB/T 9704—2012：单附件无序号末尾无标点，多附件自动编号悬挂缩进";
            //
            // txtAttachment
            //
            this.txtAttachment.Location = new System.Drawing.Point(17, 44);
            this.txtAttachment.Multiline = true;
            this.txtAttachment.Name = "txtAttachment";
            this.txtAttachment.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txtAttachment.Size = new System.Drawing.Size(400, 84);
            this.txtAttachment.TabIndex = 1;
            //
            // btnInsertAttachment
            //
            this.btnInsertAttachment.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnInsertAttachment.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnInsertAttachment.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnInsertAttachment.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnInsertAttachment.Location = new System.Drawing.Point(428, 44);
            this.btnInsertAttachment.Name = "btnInsertAttachment";
            this.btnInsertAttachment.Size = new System.Drawing.Size(76, 30);
            this.btnInsertAttachment.TabIndex = 2;
            this.btnInsertAttachment.Text = "插入附件";
            this.btnInsertAttachment.UseVisualStyleBackColor = false;
            this.btnInsertAttachment.Click += new System.EventHandler(this.btnInsertAttachment_Click);
            //
            // frmRedHeaderWizard
            //
            this.AcceptButton = this.btnOk;
            this.AutoScaleDimensions = new System.Drawing.SizeF(96F, 96F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(248)))), ((int)(((byte)(249)))), ((int)(((byte)(250)))));
            this.CancelButton = this.btnCancel;
            this.ClientSize = new System.Drawing.Size(552, 548);
            this.Controls.Add(this.grpAttachment);
            this.Controls.Add(this.btnCancel);
            this.Controls.Add(this.btnOk);
            this.Controls.Add(this.grpForm);
            this.Controls.Add(this.btnDeletePreset);
            this.Controls.Add(this.btnSavePreset);
            this.Controls.Add(this.cmbUnit);
            this.Controls.Add(this.lblUnit);
            this.Font = new System.Drawing.Font("Microsoft YaHei UI", 9F);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmRedHeaderWizard";
            this.ShowInTaskbar = false;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "可视化红头向导";
            this.grpForm.ResumeLayout(false);
            this.grpForm.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.numSize)).EndInit();
            this.grpAttachment.ResumeLayout(false);
            this.grpAttachment.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        #endregion
    }
}
