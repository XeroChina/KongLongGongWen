namespace 公文排版
{
    partial class frmTemplateRepo
    {
        private System.ComponentModel.IContainer components = null;

        private System.Windows.Forms.Label lblFolder;
        private System.Windows.Forms.Button btnChangeFolder;
        private System.Windows.Forms.Button btnOpenFolder;
        private System.Windows.Forms.TextBox txtSearch;
        private System.Windows.Forms.ListView lvTemplates;
        private System.Windows.Forms.Label lblSaveName;
        private System.Windows.Forms.TextBox txtSaveName;
        private System.Windows.Forms.Button btnNewDoc;
        private System.Windows.Forms.Button btnSaveAsTemplate;
        private System.Windows.Forms.Button btnDelete;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button btnClose;
        private System.Windows.Forms.Label lblCount;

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
            this.lblFolder = new System.Windows.Forms.Label();
            this.btnChangeFolder = new System.Windows.Forms.Button();
            this.btnOpenFolder = new System.Windows.Forms.Button();
            this.txtSearch = new System.Windows.Forms.TextBox();
            this.lvTemplates = new System.Windows.Forms.ListView();
            this.lblSaveName = new System.Windows.Forms.Label();
            this.txtSaveName = new System.Windows.Forms.TextBox();
            this.btnNewDoc = new System.Windows.Forms.Button();
            this.btnSaveAsTemplate = new System.Windows.Forms.Button();
            this.btnDelete = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.btnClose = new System.Windows.Forms.Button();
            this.lblCount = new System.Windows.Forms.Label();
            this.SuspendLayout();
            //
            // lblFolder
            //
            this.lblFolder.AutoEllipsis = true;
            this.lblFolder.BackColor = System.Drawing.Color.White;
            this.lblFolder.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.lblFolder.Location = new System.Drawing.Point(20, 18);
            this.lblFolder.Name = "lblFolder";
            this.lblFolder.Size = new System.Drawing.Size(520, 30);
            this.lblFolder.TabIndex = 0;
            this.lblFolder.Text = "(未配置)";
            //
            // btnChangeFolder
            //
            this.btnChangeFolder.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnChangeFolder.FlatAppearance.BorderSize = 0;
            this.btnChangeFolder.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnChangeFolder.ForeColor = System.Drawing.Color.White;
            this.btnChangeFolder.Location = new System.Drawing.Point(548, 18);
            this.btnChangeFolder.Name = "btnChangeFolder";
            this.btnChangeFolder.Size = new System.Drawing.Size(100, 30);
            this.btnChangeFolder.TabIndex = 1;
            this.btnChangeFolder.Text = "更改目录";
            this.btnChangeFolder.UseVisualStyleBackColor = false;
            this.btnChangeFolder.Click += new System.EventHandler(this.btnChangeFolder_Click);
            //
            // btnOpenFolder
            //
            this.btnOpenFolder.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnOpenFolder.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnOpenFolder.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnOpenFolder.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnOpenFolder.Location = new System.Drawing.Point(654, 18);
            this.btnOpenFolder.Name = "btnOpenFolder";
            this.btnOpenFolder.Size = new System.Drawing.Size(86, 30);
            this.btnOpenFolder.TabIndex = 2;
            this.btnOpenFolder.Text = "打开目录";
            this.btnOpenFolder.UseVisualStyleBackColor = false;
            this.btnOpenFolder.Click += new System.EventHandler(this.btnOpenFolder_Click);
            //
            // txtSearch
            //
            this.txtSearch.Location = new System.Drawing.Point(20, 58);
            this.txtSearch.Name = "txtSearch";
            this.txtSearch.Size = new System.Drawing.Size(260, 23);
            this.txtSearch.TabIndex = 3;
            this.txtSearch.TextChanged += new System.EventHandler(this.txtSearch_TextChanged);
            //
            // lvTemplates
            //
            this.lvTemplates.Columns.AddRange(new System.Windows.Forms.ColumnHeader[] {
            new System.Windows.Forms.ColumnHeader { Text = "名称", Width = 300 },
            new System.Windows.Forms.ColumnHeader { Text = "类型", Width = 70 },
            new System.Windows.Forms.ColumnHeader { Text = "修改时间", Width = 160 },
            new System.Windows.Forms.ColumnHeader { Text = "大小", Width = 90 }});
            this.lvTemplates.FullRowSelect = true;
            this.lvTemplates.GridLines = true;
            this.lvTemplates.HideSelection = false;
            this.lvTemplates.Location = new System.Drawing.Point(20, 90);
            this.lvTemplates.MultiSelect = false;
            this.lvTemplates.Name = "lvTemplates";
            this.lvTemplates.Size = new System.Drawing.Size(720, 320);
            this.lvTemplates.TabIndex = 4;
            this.lvTemplates.UseCompatibleStateImageBehavior = false;
            this.lvTemplates.View = System.Windows.Forms.View.Details;
            this.lvTemplates.SelectedIndexChanged += new System.EventHandler(this.lvTemplates_SelectedIndexChanged);
            this.lvTemplates.DoubleClick += new System.EventHandler(this.lvTemplates_DoubleClick);
            //
            // lblCount
            //
            this.lblCount.AutoSize = true;
            this.lblCount.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(96)))), ((int)(((byte)(100)))), ((int)(((byte)(104)))));
            this.lblCount.Location = new System.Drawing.Point(290, 63);
            this.lblCount.Name = "lblCount";
            this.lblCount.Size = new System.Drawing.Size(52, 17);
            this.lblCount.TabIndex = 5;
            this.lblCount.Text = "共 0 个";
            //
            // lblSaveName
            //
            this.lblSaveName.AutoSize = true;
            this.lblSaveName.Location = new System.Drawing.Point(20, 448);
            this.lblSaveName.Name = "lblSaveName";
            this.lblSaveName.Size = new System.Drawing.Size(92, 17);
            this.lblSaveName.TabIndex = 6;
            this.lblSaveName.Text = "存为模板名：";
            //
            // txtSaveName
            //
            this.txtSaveName.Location = new System.Drawing.Point(112, 442);
            this.txtSaveName.Name = "txtSaveName";
            this.txtSaveName.Size = new System.Drawing.Size(220, 23);
            this.txtSaveName.TabIndex = 7;
            //
            // btnNewDoc
            //
            this.btnNewDoc.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnNewDoc.Enabled = false;
            this.btnNewDoc.FlatAppearance.BorderSize = 0;
            this.btnNewDoc.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnNewDoc.ForeColor = System.Drawing.Color.White;
            this.btnNewDoc.Location = new System.Drawing.Point(360, 438);
            this.btnNewDoc.Name = "btnNewDoc";
            this.btnNewDoc.Size = new System.Drawing.Size(124, 30);
            this.btnNewDoc.TabIndex = 8;
            this.btnNewDoc.Text = "基于选中新建公文";
            this.btnNewDoc.UseVisualStyleBackColor = false;
            this.btnNewDoc.Click += new System.EventHandler(this.btnNewDoc_Click);
            //
            // btnSaveAsTemplate
            //
            this.btnSaveAsTemplate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnSaveAsTemplate.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnSaveAsTemplate.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnSaveAsTemplate.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnSaveAsTemplate.Location = new System.Drawing.Point(20, 478);
            this.btnSaveAsTemplate.Name = "btnSaveAsTemplate";
            this.btnSaveAsTemplate.Size = new System.Drawing.Size(124, 30);
            this.btnSaveAsTemplate.TabIndex = 9;
            this.btnSaveAsTemplate.Text = "当前文档存为模板";
            this.btnSaveAsTemplate.UseVisualStyleBackColor = false;
            this.btnSaveAsTemplate.Click += new System.EventHandler(this.btnSaveAsTemplate_Click);
            //
            // btnDelete
            //
            this.btnDelete.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnDelete.Enabled = false;
            this.btnDelete.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnDelete.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnDelete.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnDelete.Location = new System.Drawing.Point(152, 478);
            this.btnDelete.Name = "btnDelete";
            this.btnDelete.Size = new System.Drawing.Size(108, 30);
            this.btnDelete.TabIndex = 10;
            this.btnDelete.Text = "删除选中模板";
            this.btnDelete.UseVisualStyleBackColor = false;
            this.btnDelete.Click += new System.EventHandler(this.btnDelete_Click);
            //
            // btnRefresh
            //
            this.btnRefresh.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnRefresh.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnRefresh.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnRefresh.Location = new System.Drawing.Point(268, 478);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(88, 30);
            this.btnRefresh.TabIndex = 11;
            this.btnRefresh.Text = "刷新";
            this.btnRefresh.UseVisualStyleBackColor = false;
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            //
            // btnClose
            //
            this.btnClose.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnClose.DialogResult = System.Windows.Forms.DialogResult.Cancel;
            this.btnClose.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnClose.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnClose.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnClose.Location = new System.Drawing.Point(632, 478);
            this.btnClose.Name = "btnClose";
            this.btnClose.Size = new System.Drawing.Size(108, 30);
            this.btnClose.TabIndex = 12;
            this.btnClose.Text = "关闭";
            this.btnClose.UseVisualStyleBackColor = false;
            this.btnClose.Click += new System.EventHandler(this.btnClose_Click);
            //
            // frmTemplateRepo
            //
            this.AcceptButton = this.btnNewDoc;
            this.AutoScaleDimensions = new System.Drawing.SizeF(96F, 96F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(248)))), ((int)(((byte)(249)))), ((int)(((byte)(250)))));
            this.CancelButton = this.btnClose;
            this.ClientSize = new System.Drawing.Size(760, 520);
            this.Controls.Add(this.lblFolder);
            this.Controls.Add(this.btnChangeFolder);
            this.Controls.Add(this.btnOpenFolder);
            this.Controls.Add(this.txtSearch);
            this.Controls.Add(this.lvTemplates);
            this.Controls.Add(this.lblCount);
            this.Controls.Add(this.lblSaveName);
            this.Controls.Add(this.txtSaveName);
            this.Controls.Add(this.btnNewDoc);
            this.Controls.Add(this.btnSaveAsTemplate);
            this.Controls.Add(this.btnDelete);
            this.Controls.Add(this.btnRefresh);
            this.Controls.Add(this.btnClose);
            this.Font = new System.Drawing.Font("Microsoft YaHei UI", 9F);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmTemplateRepo";
            this.ShowInTaskbar = false;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "便携公文模板仓库";
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        #endregion
    }
}
