namespace 公文排版.TaskPanes
{
    partial class AuditTaskPane
    {
        private System.ComponentModel.IContainer components = null;

        private System.Windows.Forms.Panel pnlHeader;
        private System.Windows.Forms.Button btnReAudit;
        private System.Windows.Forms.Button btnFixAll;
        private System.Windows.Forms.Label lblSummary;
        private System.Windows.Forms.ListView lvIssues;
        private System.Windows.Forms.Panel pnlFooter;
        private System.Windows.Forms.Button btnFixSelected;
        private System.Windows.Forms.Button btnSanitize;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code

        private void InitializeComponent()
        {
            this.pnlHeader = new System.Windows.Forms.Panel();
            this.lblSummary = new System.Windows.Forms.Label();
            this.btnFixAll = new System.Windows.Forms.Button();
            this.btnReAudit = new System.Windows.Forms.Button();
            this.lvIssues = new System.Windows.Forms.ListView();
            this.pnlFooter = new System.Windows.Forms.Panel();
            this.btnSanitize = new System.Windows.Forms.Button();
            this.btnFixSelected = new System.Windows.Forms.Button();
            this.pnlHeader.SuspendLayout();
            this.pnlFooter.SuspendLayout();
            this.SuspendLayout();
            //
            // pnlHeader
            //
            this.pnlHeader.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(248)))), ((int)(((byte)(249)))), ((int)(((byte)(250)))));
            this.pnlHeader.Controls.Add(this.lblSummary);
            this.pnlHeader.Controls.Add(this.btnFixAll);
            this.pnlHeader.Controls.Add(this.btnReAudit);
            this.pnlHeader.Dock = System.Windows.Forms.DockStyle.Top;
            this.pnlHeader.Location = new System.Drawing.Point(0, 0);
            this.pnlHeader.Name = "pnlHeader";
            this.pnlHeader.Size = new System.Drawing.Size(340, 78);
            this.pnlHeader.TabIndex = 0;
            //
            // btnReAudit
            //
            this.btnReAudit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnReAudit.FlatAppearance.BorderSize = 0;
            this.btnReAudit.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnReAudit.ForeColor = System.Drawing.Color.White;
            this.btnReAudit.Location = new System.Drawing.Point(10, 10);
            this.btnReAudit.Name = "btnReAudit";
            this.btnReAudit.Size = new System.Drawing.Size(92, 28);
            this.btnReAudit.TabIndex = 0;
            this.btnReAudit.Text = "重新体检";
            this.btnReAudit.UseVisualStyleBackColor = false;
            this.btnReAudit.Click += new System.EventHandler(this.btnReAudit_Click);
            //
            // btnFixAll
            //
            this.btnFixAll.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnFixAll.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnFixAll.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnFixAll.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnFixAll.Location = new System.Drawing.Point(110, 10);
            this.btnFixAll.Name = "btnFixAll";
            this.btnFixAll.Size = new System.Drawing.Size(124, 28);
            this.btnFixAll.TabIndex = 1;
            this.btnFixAll.Text = "一键修复全部可修项";
            this.btnFixAll.UseVisualStyleBackColor = false;
            this.btnFixAll.Click += new System.EventHandler(this.btnFixAll_Click);
            //
            // lblSummary
            //
            this.lblSummary.AutoSize = true;
            this.lblSummary.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(96)))), ((int)(((byte)(100)))), ((int)(((byte)(104)))));
            this.lblSummary.Location = new System.Drawing.Point(10, 48);
            this.lblSummary.Name = "lblSummary";
            this.lblSummary.Size = new System.Drawing.Size(70, 17);
            this.lblSummary.TabIndex = 2;
            this.lblSummary.Text = "尚未体检";
            //
            // lvIssues
            //
            this.lvIssues.Columns.AddRange(new System.Windows.Forms.ColumnHeader[] {
            new System.Windows.Forms.ColumnHeader { Text = "级别", Width = 44 },
            new System.Windows.Forms.ColumnHeader { Text = "问题", Width = 108 },
            new System.Windows.Forms.ColumnHeader { Text = "位置", Width = 62 },
            new System.Windows.Forms.ColumnHeader { Text = "原文片段", Width = 110 }});
            this.lvIssues.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lvIssues.FullRowSelect = true;
            this.lvIssues.GridLines = true;
            this.lvIssues.HideSelection = false;
            this.lvIssues.Location = new System.Drawing.Point(0, 78);
            this.lvIssues.MultiSelect = false;
            this.lvIssues.Name = "lvIssues";
            this.lvIssues.Size = new System.Drawing.Size(340, 372);
            this.lvIssues.TabIndex = 1;
            this.lvIssues.UseCompatibleStateImageBehavior = false;
            this.lvIssues.View = System.Windows.Forms.View.Details;
            this.lvIssues.Click += new System.EventHandler(this.lvIssues_Click);
            this.lvIssues.SelectedIndexChanged += new System.EventHandler(this.lvIssues_SelectedIndexChanged);
            //
            // pnlFooter
            //
            this.pnlFooter.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(248)))), ((int)(((byte)(249)))), ((int)(((byte)(250)))));
            this.pnlFooter.Controls.Add(this.btnSanitize);
            this.pnlFooter.Controls.Add(this.btnFixSelected);
            this.pnlFooter.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.pnlFooter.Location = new System.Drawing.Point(0, 450);
            this.pnlFooter.Name = "pnlFooter";
            this.pnlFooter.Size = new System.Drawing.Size(340, 70);
            this.pnlFooter.TabIndex = 2;
            //
            // btnFixSelected
            //
            this.btnFixSelected.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnFixSelected.Enabled = false;
            this.btnFixSelected.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnFixSelected.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnFixSelected.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnFixSelected.Location = new System.Drawing.Point(10, 10);
            this.btnFixSelected.Name = "btnFixSelected";
            this.btnFixSelected.Size = new System.Drawing.Size(142, 28);
            this.btnFixSelected.TabIndex = 0;
            this.btnFixSelected.Text = "修复选中项";
            this.btnFixSelected.UseVisualStyleBackColor = false;
            this.btnFixSelected.Click += new System.EventHandler(this.btnFixSelected_Click);
            //
            // btnSanitize
            //
            this.btnSanitize.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnSanitize.FlatAppearance.BorderSize = 0;
            this.btnSanitize.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnSanitize.ForeColor = System.Drawing.Color.White;
            this.btnSanitize.Location = new System.Drawing.Point(10, 42);
            this.btnSanitize.Name = "btnSanitize";
            this.btnSanitize.Size = new System.Drawing.Size(320, 24);
            this.btnSanitize.TabIndex = 1;
            this.btnSanitize.Text = "进入清洁定稿脱敏...";
            this.btnSanitize.UseVisualStyleBackColor = false;
            this.btnSanitize.Click += new System.EventHandler(this.btnSanitize_Click);
            //
            // AuditTaskPane
            //
            this.AutoScaleDimensions = new System.Drawing.SizeF(96F, 96F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi;
            this.BackColor = System.Drawing.Color.White;
            this.Controls.Add(this.lvIssues);
            this.Controls.Add(this.pnlFooter);
            this.Controls.Add(this.pnlHeader);
            this.Font = new System.Drawing.Font("Microsoft YaHei UI", 9F);
            this.Name = "AuditTaskPane";
            this.Size = new System.Drawing.Size(340, 520);
            this.pnlHeader.ResumeLayout(false);
            this.pnlHeader.PerformLayout();
            this.pnlFooter.ResumeLayout(false);
            this.ResumeLayout(false);
        }

        #endregion
    }
}
