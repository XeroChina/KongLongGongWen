namespace 公文排版
{
    partial class frmAutoFormatPreview
    {
        private System.ComponentModel.IContainer components = null;

        private System.Windows.Forms.Label lblPreset;
        private System.Windows.Forms.Label lblSummaryTitle;
        private System.Windows.Forms.TextBox txtSummary;
        private System.Windows.Forms.GroupBox grpOptions;
        private System.Windows.Forms.CheckBox chkPageSetup;
        private System.Windows.Forms.CheckBox chkRemoveEmpty;
        private System.Windows.Forms.CheckBox chkNormalizeBreaks;
        private System.Windows.Forms.CheckBox chkConvertPunctuation;
        private System.Windows.Forms.CheckBox chkUnifyLatin;
        private System.Windows.Forms.CheckBox chkApplyStyles;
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
            this.lblPreset = new System.Windows.Forms.Label();
            this.lblSummaryTitle = new System.Windows.Forms.Label();
            this.txtSummary = new System.Windows.Forms.TextBox();
            this.grpOptions = new System.Windows.Forms.GroupBox();
            this.chkPageSetup = new System.Windows.Forms.CheckBox();
            this.chkRemoveEmpty = new System.Windows.Forms.CheckBox();
            this.chkNormalizeBreaks = new System.Windows.Forms.CheckBox();
            this.chkConvertPunctuation = new System.Windows.Forms.CheckBox();
            this.chkUnifyLatin = new System.Windows.Forms.CheckBox();
            this.chkApplyStyles = new System.Windows.Forms.CheckBox();
            this.btnOk = new System.Windows.Forms.Button();
            this.btnCancel = new System.Windows.Forms.Button();
            this.grpOptions.SuspendLayout();
            this.SuspendLayout();
            //
            // lblPreset
            //
            this.lblPreset.AutoSize = true;
            this.lblPreset.Font = new System.Drawing.Font("Microsoft YaHei UI", 10.5F, System.Drawing.FontStyle.Bold);
            this.lblPreset.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.lblPreset.Location = new System.Drawing.Point(20, 18);
            this.lblPreset.Name = "lblPreset";
            this.lblPreset.Size = new System.Drawing.Size(140, 20);
            this.lblPreset.TabIndex = 0;
            this.lblPreset.Text = "当前排版方案：";
            //
            // lblSummaryTitle
            //
            this.lblSummaryTitle.AutoSize = true;
            this.lblSummaryTitle.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(95)))), ((int)(((byte)(99)))), ((int)(((byte)(104)))));
            this.lblSummaryTitle.Location = new System.Drawing.Point(20, 52);
            this.lblSummaryTitle.Name = "lblSummaryTitle";
            this.lblSummaryTitle.Size = new System.Drawing.Size(120, 17);
            this.lblSummaryTitle.TabIndex = 1;
            this.lblSummaryTitle.Text = "要素识别结果预览";
            //
            // txtSummary
            //
            this.txtSummary.BackColor = System.Drawing.Color.White;
            this.txtSummary.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSummary.Font = new System.Drawing.Font("Microsoft YaHei UI", 9.5F);
            this.txtSummary.Location = new System.Drawing.Point(20, 76);
            this.txtSummary.Multiline = true;
            this.txtSummary.Name = "txtSummary";
            this.txtSummary.ReadOnly = true;
            this.txtSummary.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.txtSummary.Size = new System.Drawing.Size(500, 148);
            this.txtSummary.TabIndex = 2;
            this.txtSummary.TabStop = false;
            //
            // grpOptions
            //
            this.grpOptions.Controls.Add(this.chkPageSetup);
            this.grpOptions.Controls.Add(this.chkRemoveEmpty);
            this.grpOptions.Controls.Add(this.chkNormalizeBreaks);
            this.grpOptions.Controls.Add(this.chkConvertPunctuation);
            this.grpOptions.Controls.Add(this.chkUnifyLatin);
            this.grpOptions.Controls.Add(this.chkApplyStyles);
            this.grpOptions.Location = new System.Drawing.Point(20, 238);
            this.grpOptions.Name = "grpOptions";
            this.grpOptions.Size = new System.Drawing.Size(500, 192);
            this.grpOptions.TabIndex = 3;
            this.grpOptions.TabStop = false;
            this.grpOptions.Text = "排版选项";
            //
            // chkPageSetup
            //
            this.chkPageSetup.AutoSize = true;
            this.chkPageSetup.Location = new System.Drawing.Point(16, 28);
            this.chkPageSetup.Name = "chkPageSetup";
            this.chkPageSetup.Size = new System.Drawing.Size(380, 21);
            this.chkPageSetup.TabIndex = 0;
            this.chkPageSetup.Text = "应用公文页面与网格设置（A4 边距、22 行 × 28 字、固定行距基准）";
            this.chkPageSetup.UseVisualStyleBackColor = true;
            //
            // chkRemoveEmpty
            //
            this.chkRemoveEmpty.AutoSize = true;
            this.chkRemoveEmpty.Location = new System.Drawing.Point(16, 55);
            this.chkRemoveEmpty.Name = "chkRemoveEmpty";
            this.chkRemoveEmpty.Size = new System.Drawing.Size(260, 21);
            this.chkRemoveEmpty.TabIndex = 1;
            this.chkRemoveEmpty.Text = "删除空行（跳过表格与含图段落）";
            this.chkRemoveEmpty.UseVisualStyleBackColor = true;
            //
            // chkNormalizeBreaks
            //
            this.chkNormalizeBreaks.AutoSize = true;
            this.chkNormalizeBreaks.Location = new System.Drawing.Point(16, 82);
            this.chkNormalizeBreaks.Name = "chkNormalizeBreaks";
            this.chkNormalizeBreaks.Size = new System.Drawing.Size(320, 21);
            this.chkNormalizeBreaks.TabIndex = 2;
            this.chkNormalizeBreaks.Text = "软回车转回车并清理段首尾多余空格";
            this.chkNormalizeBreaks.UseVisualStyleBackColor = true;
            //
            // chkConvertPunctuation
            //
            this.chkConvertPunctuation.AutoSize = true;
            this.chkConvertPunctuation.Location = new System.Drawing.Point(16, 109);
            this.chkConvertPunctuation.Name = "chkConvertPunctuation";
            this.chkConvertPunctuation.Size = new System.Drawing.Size(440, 21);
            this.chkConvertPunctuation.TabIndex = 3;
            this.chkConvertPunctuation.Text = "英文标点转中文标点（保护数字小数点、三级标题半角 . 与网址编号）";
            this.chkConvertPunctuation.UseVisualStyleBackColor = true;
            //
            // chkUnifyLatin
            //
            this.chkUnifyLatin.AutoSize = true;
            this.chkUnifyLatin.Location = new System.Drawing.Point(16, 136);
            this.chkUnifyLatin.Name = "chkUnifyLatin";
            this.chkUnifyLatin.Size = new System.Drawing.Size(360, 21);
            this.chkUnifyLatin.TabIndex = 4;
            this.chkUnifyLatin.Text = "西文/数字统一为预设西文字体（默认 Times New Roman）";
            this.chkUnifyLatin.UseVisualStyleBackColor = true;
            //
            // chkApplyStyles
            //
            this.chkApplyStyles.AutoSize = true;
            this.chkApplyStyles.Location = new System.Drawing.Point(16, 163);
            this.chkApplyStyles.Name = "chkApplyStyles";
            this.chkApplyStyles.Size = new System.Drawing.Size(420, 21);
            this.chkApplyStyles.TabIndex = 5;
            this.chkApplyStyles.Text = "按识别结果套用主标题/副标题/主送/1~4 级/段内标题/正文/附件/落款样式";
            this.chkApplyStyles.UseVisualStyleBackColor = true;
            //
            // btnOk
            //
            this.btnOk.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnOk.DialogResult = System.Windows.Forms.DialogResult.OK;
            this.btnOk.FlatAppearance.BorderSize = 0;
            this.btnOk.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnOk.ForeColor = System.Drawing.Color.White;
            this.btnOk.Location = new System.Drawing.Point(288, 446);
            this.btnOk.Name = "btnOk";
            this.btnOk.Size = new System.Drawing.Size(108, 32);
            this.btnOk.TabIndex = 4;
            this.btnOk.Text = "开始排版";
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
            this.btnCancel.Location = new System.Drawing.Point(406, 446);
            this.btnCancel.Name = "btnCancel";
            this.btnCancel.Size = new System.Drawing.Size(108, 32);
            this.btnCancel.TabIndex = 5;
            this.btnCancel.Text = "取消";
            this.btnCancel.UseVisualStyleBackColor = false;
            //
            // frmAutoFormatPreview
            //
            this.AcceptButton = this.btnOk;
            this.AutoScaleDimensions = new System.Drawing.SizeF(96F, 96F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(248)))), ((int)(((byte)(249)))), ((int)(((byte)(250)))));
            this.CancelButton = this.btnCancel;
            this.ClientSize = new System.Drawing.Size(540, 494);
            this.Controls.Add(this.btnCancel);
            this.Controls.Add(this.btnOk);
            this.Controls.Add(this.grpOptions);
            this.Controls.Add(this.txtSummary);
            this.Controls.Add(this.lblSummaryTitle);
            this.Controls.Add(this.lblPreset);
            this.Font = new System.Drawing.Font("Microsoft YaHei UI", 9F);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmAutoFormatPreview";
            this.ShowInTaskbar = false;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "一键智能排版预览";
            this.grpOptions.ResumeLayout(false);
            this.grpOptions.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        #endregion
    }
}
