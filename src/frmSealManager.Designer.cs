namespace 公文排版
{
    partial class frmSealManager
    {
        private System.ComponentModel.IContainer components = null;

        private System.Windows.Forms.Label lblWarning;
        private System.Windows.Forms.ListView lvSeals;
        private System.Windows.Forms.GroupBox grpEdit;
        private System.Windows.Forms.Label lblSealName;
        private System.Windows.Forms.TextBox txtSealName;
        private System.Windows.Forms.Label lblImage;
        private System.Windows.Forms.TextBox txtImagePath;
        private System.Windows.Forms.Button btnCopyToPortable;
        private System.Windows.Forms.Label lblWidth;
        private System.Windows.Forms.NumericUpDown numWidth;
        private System.Windows.Forms.Label lblWidthUnit;
        private System.Windows.Forms.PictureBox picPreview;
        private System.Windows.Forms.Label lblProtection;
        private System.Windows.Forms.Button btnSetPassword;
        private System.Windows.Forms.Button btnClearPassword;
        private System.Windows.Forms.Button btnAdd;
        private System.Windows.Forms.Button btnSave;
        private System.Windows.Forms.Button btnDelete;
        private System.Windows.Forms.Button btnInsert;
        private System.Windows.Forms.Button btnClose;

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
            this.lblWarning = new System.Windows.Forms.Label();
            this.lvSeals = new System.Windows.Forms.ListView();
            this.grpEdit = new System.Windows.Forms.GroupBox();
            this.lblSealName = new System.Windows.Forms.Label();
            this.txtSealName = new System.Windows.Forms.TextBox();
            this.lblImage = new System.Windows.Forms.Label();
            this.txtImagePath = new System.Windows.Forms.TextBox();
            this.btnCopyToPortable = new System.Windows.Forms.Button();
            this.lblWidth = new System.Windows.Forms.Label();
            this.numWidth = new System.Windows.Forms.NumericUpDown();
            this.lblWidthUnit = new System.Windows.Forms.Label();
            this.picPreview = new System.Windows.Forms.PictureBox();
            this.lblProtection = new System.Windows.Forms.Label();
            this.btnSetPassword = new System.Windows.Forms.Button();
            this.btnClearPassword = new System.Windows.Forms.Button();
            this.btnAdd = new System.Windows.Forms.Button();
            this.btnSave = new System.Windows.Forms.Button();
            this.btnDelete = new System.Windows.Forms.Button();
            this.btnInsert = new System.Windows.Forms.Button();
            this.btnClose = new System.Windows.Forms.Button();
            this.grpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.numWidth)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.picPreview)).BeginInit();
            this.SuspendLayout();
            //
            // lblWarning
            //
            this.lblWarning.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(248)))), ((int)(((byte)(220)))));
            this.lblWarning.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.lblWarning.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(120)))), ((int)(((byte)(90)))), ((int)(((byte)(20)))));
            this.lblWarning.Location = new System.Drawing.Point(20, 14);
            this.lblWarning.Name = "lblWarning";
            this.lblWarning.Size = new System.Drawing.Size(880, 36);
            this.lblWarning.TabIndex = 0;
            this.lblWarning.Text = "安全边界：此密码锁仅用于防误盖与防临时借用，印章图片仍为明文存储，不防物理拷贝原图。";
            this.lblWarning.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            //
            // lvSeals
            //
            this.lvSeals.Columns.AddRange(new System.Windows.Forms.ColumnHeader[] {
            new System.Windows.Forms.ColumnHeader { Text = "印章名称", Width = 140 },
            new System.Windows.Forms.ColumnHeader { Text = "宽度(mm)", Width = 70 },
            new System.Windows.Forms.ColumnHeader { Text = "保护状态", Width = 96 }});
            this.lvSeals.FullRowSelect = true;
            this.lvSeals.GridLines = true;
            this.lvSeals.HideSelection = false;
            this.lvSeals.Location = new System.Drawing.Point(20, 60);
            this.lvSeals.MultiSelect = false;
            this.lvSeals.Name = "lvSeals";
            this.lvSeals.Size = new System.Drawing.Size(320, 420);
            this.lvSeals.TabIndex = 1;
            this.lvSeals.UseCompatibleStateImageBehavior = false;
            this.lvSeals.View = System.Windows.Forms.View.Details;
            this.lvSeals.SelectedIndexChanged += new System.EventHandler(this.lvSeals_SelectedIndexChanged);
            //
            // grpEdit
            //
            this.grpEdit.Controls.Add(this.lblSealName);
            this.grpEdit.Controls.Add(this.txtSealName);
            this.grpEdit.Controls.Add(this.lblImage);
            this.grpEdit.Controls.Add(this.txtImagePath);
            this.grpEdit.Controls.Add(this.btnCopyToPortable);
            this.grpEdit.Controls.Add(this.lblWidth);
            this.grpEdit.Controls.Add(this.numWidth);
            this.grpEdit.Controls.Add(this.lblWidthUnit);
            this.grpEdit.Controls.Add(this.picPreview);
            this.grpEdit.Controls.Add(this.lblProtection);
            this.grpEdit.Controls.Add(this.btnSetPassword);
            this.grpEdit.Controls.Add(this.btnClearPassword);
            this.grpEdit.Location = new System.Drawing.Point(356, 60);
            this.grpEdit.Name = "grpEdit";
            this.grpEdit.Size = new System.Drawing.Size(544, 420);
            this.grpEdit.TabIndex = 2;
            this.grpEdit.TabStop = false;
            this.grpEdit.Text = "印章属性";
            //
            // lblSealName
            //
            this.lblSealName.AutoSize = true;
            this.lblSealName.Location = new System.Drawing.Point(16, 30);
            this.lblSealName.Name = "lblSealName";
            this.lblSealName.Size = new System.Drawing.Size(68, 17);
            this.lblSealName.TabIndex = 0;
            this.lblSealName.Text = "印章名称";
            //
            // txtSealName
            //
            this.txtSealName.Location = new System.Drawing.Point(110, 26);
            this.txtSealName.Name = "txtSealName";
            this.txtSealName.Size = new System.Drawing.Size(400, 23);
            this.txtSealName.TabIndex = 1;
            //
            // lblImage
            //
            this.lblImage.AutoSize = true;
            this.lblImage.Location = new System.Drawing.Point(16, 66);
            this.lblImage.Name = "lblImage";
            this.lblImage.Size = new System.Drawing.Size(68, 17);
            this.lblImage.TabIndex = 2;
            this.lblImage.Text = "图片路径";
            //
            // txtImagePath
            //
            this.txtImagePath.Location = new System.Drawing.Point(110, 62);
            this.txtImagePath.Name = "txtImagePath";
            this.txtImagePath.Size = new System.Drawing.Size(310, 23);
            this.txtImagePath.TabIndex = 3;
            this.txtImagePath.Leave += new System.EventHandler(this.txtImagePath_Leave);
            //
            // btnCopyToPortable
            //
            this.btnCopyToPortable.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnCopyToPortable.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnCopyToPortable.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnCopyToPortable.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnCopyToPortable.Location = new System.Drawing.Point(428, 60);
            this.btnCopyToPortable.Name = "btnCopyToPortable";
            this.btnCopyToPortable.Size = new System.Drawing.Size(100, 27);
            this.btnCopyToPortable.TabIndex = 4;
            this.btnCopyToPortable.Text = "复制到便携目录";
            this.btnCopyToPortable.UseVisualStyleBackColor = false;
            this.btnCopyToPortable.Click += new System.EventHandler(this.btnCopyToPortable_Click);
            //
            // lblWidth
            //
            this.lblWidth.AutoSize = true;
            this.lblWidth.Location = new System.Drawing.Point(16, 102);
            this.lblWidth.Name = "lblWidth";
            this.lblWidth.Size = new System.Drawing.Size(68, 17);
            this.lblWidth.TabIndex = 5;
            this.lblWidth.Text = "宽度 mm";
            //
            // numWidth
            //
            this.numWidth.DecimalPlaces = 1;
            this.numWidth.Increment = new decimal(new int[] {
            1,
            0,
            0,
            65536});
            this.numWidth.Location = new System.Drawing.Point(110, 99);
            this.numWidth.Maximum = new decimal(new int[] {
            500,
            0,
            0,
            0});
            this.numWidth.Minimum = new decimal(new int[] {
            5,
            0,
            0,
            0});
            this.numWidth.Name = "numWidth";
            this.numWidth.Size = new System.Drawing.Size(110, 23);
            this.numWidth.TabIndex = 6;
            this.numWidth.Value = new decimal(new int[] {
            42,
            0,
            0,
            0});
            //
            // lblWidthUnit
            //
            this.lblWidthUnit.AutoSize = true;
            this.lblWidthUnit.Location = new System.Drawing.Point(228, 102);
            this.lblWidthUnit.Name = "lblWidthUnit";
            this.lblWidthUnit.Size = new System.Drawing.Size(164, 17);
            this.lblWidthUnit.TabIndex = 7;
            this.lblWidthUnit.Text = "mm（默认 42.0，按宽等比缩放）";
            //
            // picPreview
            //
            this.picPreview.BackColor = System.Drawing.Color.White;
            this.picPreview.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.picPreview.Location = new System.Drawing.Point(16, 134);
            this.picPreview.Name = "picPreview";
            this.picPreview.Size = new System.Drawing.Size(200, 200);
            this.picPreview.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
            this.picPreview.TabIndex = 8;
            this.picPreview.TabStop = false;
            //
            // lblProtection
            //
            this.lblProtection.AutoSize = true;
            this.lblProtection.Location = new System.Drawing.Point(240, 140);
            this.lblProtection.Name = "lblProtection";
            this.lblProtection.Size = new System.Drawing.Size(148, 17);
            this.lblProtection.TabIndex = 9;
            this.lblProtection.Text = "保护状态：未设口令";
            //
            // btnSetPassword
            //
            this.btnSetPassword.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnSetPassword.FlatAppearance.BorderSize = 0;
            this.btnSetPassword.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnSetPassword.ForeColor = System.Drawing.Color.White;
            this.btnSetPassword.Location = new System.Drawing.Point(240, 176);
            this.btnSetPassword.Name = "btnSetPassword";
            this.btnSetPassword.Size = new System.Drawing.Size(116, 30);
            this.btnSetPassword.TabIndex = 10;
            this.btnSetPassword.Text = "设置口令";
            this.btnSetPassword.UseVisualStyleBackColor = false;
            this.btnSetPassword.Click += new System.EventHandler(this.btnSetPassword_Click);
            //
            // btnClearPassword
            //
            this.btnClearPassword.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnClearPassword.Enabled = false;
            this.btnClearPassword.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnClearPassword.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnClearPassword.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnClearPassword.Location = new System.Drawing.Point(364, 176);
            this.btnClearPassword.Name = "btnClearPassword";
            this.btnClearPassword.Size = new System.Drawing.Size(116, 30);
            this.btnClearPassword.TabIndex = 11;
            this.btnClearPassword.Text = "清除口令";
            this.btnClearPassword.UseVisualStyleBackColor = false;
            this.btnClearPassword.Click += new System.EventHandler(this.btnClearPassword_Click);
            //
            // btnAdd
            //
            this.btnAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnAdd.FlatAppearance.BorderSize = 0;
            this.btnAdd.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnAdd.ForeColor = System.Drawing.Color.White;
            this.btnAdd.Location = new System.Drawing.Point(20, 500);
            this.btnAdd.Name = "btnAdd";
            this.btnAdd.Size = new System.Drawing.Size(96, 32);
            this.btnAdd.TabIndex = 3;
            this.btnAdd.Text = "新增印章";
            this.btnAdd.UseVisualStyleBackColor = false;
            this.btnAdd.Click += new System.EventHandler(this.btnAdd_Click);
            //
            // btnSave
            //
            this.btnSave.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnSave.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnSave.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnSave.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnSave.Location = new System.Drawing.Point(124, 500);
            this.btnSave.Name = "btnSave";
            this.btnSave.Size = new System.Drawing.Size(96, 32);
            this.btnSave.TabIndex = 4;
            this.btnSave.Text = "保存修改";
            this.btnSave.UseVisualStyleBackColor = false;
            this.btnSave.Click += new System.EventHandler(this.btnSave_Click);
            //
            // btnDelete
            //
            this.btnDelete.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnDelete.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnDelete.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnDelete.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnDelete.Location = new System.Drawing.Point(228, 500);
            this.btnDelete.Name = "btnDelete";
            this.btnDelete.Size = new System.Drawing.Size(96, 32);
            this.btnDelete.TabIndex = 5;
            this.btnDelete.Text = "删除印章";
            this.btnDelete.UseVisualStyleBackColor = false;
            this.btnDelete.Click += new System.EventHandler(this.btnDelete_Click);
            //
            // btnInsert
            //
            this.btnInsert.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnInsert.FlatAppearance.BorderSize = 0;
            this.btnInsert.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnInsert.ForeColor = System.Drawing.Color.White;
            this.btnInsert.Location = new System.Drawing.Point(640, 500);
            this.btnInsert.Name = "btnInsert";
            this.btnInsert.Size = new System.Drawing.Size(130, 32);
            this.btnInsert.TabIndex = 6;
            this.btnInsert.Text = "插入选中印章";
            this.btnInsert.UseVisualStyleBackColor = false;
            this.btnInsert.Click += new System.EventHandler(this.btnInsert_Click);
            //
            // btnClose
            //
            this.btnClose.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(241)))), ((int)(((byte)(243)))), ((int)(((byte)(244)))));
            this.btnClose.DialogResult = System.Windows.Forms.DialogResult.Cancel;
            this.btnClose.FlatAppearance.BorderColor = System.Drawing.Color.FromArgb(((int)(((byte)(218)))), ((int)(((byte)(220)))), ((int)(((byte)(224)))));
            this.btnClose.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnClose.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(60)))), ((int)(((byte)(64)))), ((int)(((byte)(67)))));
            this.btnClose.Location = new System.Drawing.Point(780, 500);
            this.btnClose.Name = "btnClose";
            this.btnClose.Size = new System.Drawing.Size(100, 32);
            this.btnClose.TabIndex = 7;
            this.btnClose.Text = "关闭";
            this.btnClose.UseVisualStyleBackColor = false;
            this.btnClose.Click += new System.EventHandler(this.btnClose_Click);
            //
            // frmSealManager
            //
            this.AutoScaleDimensions = new System.Drawing.SizeF(96F, 96F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(248)))), ((int)(((byte)(249)))), ((int)(((byte)(250)))));
            this.CancelButton = this.btnClose;
            this.ClientSize = new System.Drawing.Size(920, 550);
            this.Controls.Add(this.lblWarning);
            this.Controls.Add(this.lvSeals);
            this.Controls.Add(this.grpEdit);
            this.Controls.Add(this.btnAdd);
            this.Controls.Add(this.btnSave);
            this.Controls.Add(this.btnDelete);
            this.Controls.Add(this.btnInsert);
            this.Controls.Add(this.btnClose);
            this.Font = new System.Drawing.Font("Microsoft YaHei UI", 9F);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmSealManager";
            this.ShowInTaskbar = false;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "电子签章管理";
            this.grpEdit.ResumeLayout(false);
            this.grpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.numWidth)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.picPreview)).EndInit();
            this.ResumeLayout(false);
        }

        #endregion
    }
}
