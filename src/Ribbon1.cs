using System;
using System.Drawing;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using MSOffice = Microsoft.Office.Core;
using Microsoft.Office.Tools.Ribbon;
using System.Diagnostics;
using System.IO;
using 公文排版.Models;
using 公文排版.Services;

namespace 公文排版
{
    public partial class Ribbon1
    {
        // ============ 共享字段 ============
        internal MSWord.Application WordApp;                 // Word Application
        internal System.Speech.Synthesis.SpeechSynthesizer sp; // 语音模块
        internal frmPaperSetup fp;                           // 页面设置窗体
        internal string wps = "";                            // 宿主程序名

        // 字体变量
        internal Font iniTitle;
        internal Font iniTitle1;
        internal Font iniTitle2;
        internal Font iniTitle3;
        internal Font iniTitle4;
        internal Font iniNormal;
        internal Font iniHead;
        internal Font iniName;
        internal Font iniFoot;
        internal Font iniPageNumber;

        internal bool IsWps => wps.IndexOf("WPS", StringComparison.OrdinalIgnoreCase) >= 0;

        internal FormatPreset ActivePreset
        {
            get { return PresetService.Current.GetActivePreset(); }
        }

        // ============ 功能区载入/关闭 ============
        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {
            try
            {
                btnAbout.Description = "关于小恐龙公文排版助手";
                wps = System.Windows.Forms.Application.ProductName;

                if (wps.Contains("2007"))
                {
                    MessageBox.Show("公文排版助手不再支持 MS Office 2007 \r\n\t 请安装旧版插件(v1.0.8.3 版本),或者升级您的 Office 版本! ",
                        "小恐龙公文排版助手", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Ribbon1_Load 外观设置: " + ex.Message);
            }

            // 语音初始化
            try
            {
                sp = new System.Speech.Synthesis.SpeechSynthesizer();
                sp.SpeakCompleted += Sp_SpeakCompleted;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("语音模块初始化失败: " + ex.Message);
                btnSpeak.Enabled = false;
                btnSpeak.ScreenTip = "操作系统语音模块加载失败，该功能无法使用！";
            }

            // 初始化标题序号菜单和 Word 事件
            string[] index = { "0", "一", "二", "三", "四", "五", "六", "七", "八", "九", "十",
                               "十一", "十二", "十三", "十四", "十五", "十六", "十七", "十八", "十九", "二十" };
            try
            {
                WordApp = Globals.ThisAddIn.Application;
                WordApp.WindowSelectionChange += WordApp_WindowSelectionChange;

                mnuTitle1.Items.Clear();
                mnuTitle2.Items.Clear();
                mnuTitle3.Items.Clear();
                mnuTitle4.Items.Clear();

                for (int i = 1; i < 21; i++)
                {
                    var mnuTitle1_item = this.Factory.CreateRibbonButton();
                    var mnuTitle2_item = this.Factory.CreateRibbonButton();
                    var mnuTitle3_item = this.Factory.CreateRibbonButton();
                    var mnuTitle4_item = this.Factory.CreateRibbonButton();

                    mnuTitle1_item.Label = "标题" + index[i] + "、";
                    mnuTitle2_item.Label = "标题（" + index[i] + "）";
                    mnuTitle3_item.Label = "标题" + i + ".";
                    mnuTitle4_item.Label = "标题（" + i + "）";

                    mnuTitle1_item.ShowImage = false;
                    mnuTitle2_item.ShowImage = false;
                    mnuTitle3_item.ShowImage = false;
                    mnuTitle4_item.ShowImage = false;

                    mnuTitle1_item.Tag = i;
                    mnuTitle2_item.Tag = i;
                    mnuTitle3_item.Tag = i;
                    mnuTitle4_item.Tag = i;

                    mnuTitle1_item.Click += MnuTitle1_item_Click;
                    mnuTitle2_item.Click += MnuTitle2_item_Click;
                    mnuTitle3_item.Click += MnuTitle3_item_Click;
                    mnuTitle4_item.Click += MnuTitle4_item_Click;

                    mnuTitle1.Items.Add(mnuTitle1_item);
                    mnuTitle2.Items.Add(mnuTitle2_item);
                    mnuTitle3.Items.Add(mnuTitle3_item);
                    mnuTitle4.Items.Add(mnuTitle4_item);
                }

                if (WordApp.Documents.Count < 1) Globals.ThisAddIn.ControlEnable(false);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source,
                    "小恐龙公文排版助手载入时出错", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }

            ReadSetting();
            LoadVBA();
        }

        private void Ribbon1_Close(object sender, EventArgs e)
        {
            try
            {
                try { if (WordApp != null) WordApp.WindowSelectionChange -= WordApp_WindowSelectionChange; } catch { }

                if (sp != null) { sp.Dispose(); sp = null; }
                if (fp != null) { if (!fp.IsDisposed) fp.Dispose(); fp = null; }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Ribbon1_Close: " + ex.Message);
            }
        }

        private void WordApp_WindowSelectionChange(MSWord.Selection Sel)
        {
            try
            {
                if (Sel == null) return;

                btnUnderDot.Checked = Sel.Range.Font.EmphasisMark == MSWord.WdEmphasisMark.wdEmphasisMarkUnderSolidCircle;
                btnHideFont.Checked = Sel.Range.Font.Hidden != 0;

                bool hasSelection = Sel.Type == MSWord.WdSelectionType.wdSelectionNormal && Sel.Text.Length > 1;
                btnFormatDelSelectSpace.Enabled = hasSelection;
                btnFormatDelSelectEmptyLine.Enabled = hasSelection;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("WordApp_WindowSelectionChange: " + ex.Message);
            }
        }

            // ============ 字体配置 ============
        internal void ReadSetting()
        {
            FormatPreset preset = ActivePreset;

            iniTitle = preset.DocTitle.ToDrawingFont();
            iniTitle1 = preset.Heading1.ToDrawingFont();
            iniTitle2 = preset.Heading2.ToDrawingFont();
            iniTitle3 = preset.Heading3.ToDrawingFont();
            iniTitle4 = preset.Heading4.ToDrawingFont();
            iniNormal = preset.BodyText.ToDrawingFont();
            iniHead = preset.HeaderElement.ToDrawingFont();
            iniName = preset.SignerName.ToDrawingFont();
            iniFoot = preset.BanjiText.ToDrawingFont();
            iniPageNumber = preset.PageNumber.ToDrawingFont();

            iniTitle = FormatFontSize(iniTitle);
            iniTitle1 = FormatFontSize(iniTitle1);
            iniTitle2 = FormatFontSize(iniTitle2);
            iniTitle3 = FormatFontSize(iniTitle3);
            iniTitle4 = FormatFontSize(iniTitle4);
            iniNormal = FormatFontSize(iniNormal);
            iniHead = FormatFontSize(iniHead);
            iniName = FormatFontSize(iniName);
            iniFoot = FormatFontSize(iniFoot);
            iniPageNumber = FormatFontSize(iniPageNumber);

            string modeLabel = preset.NumberingMode == TitleNumberingMode.WordList ? "Word自动编号" : "纯文本序号";
            btnTitleHei.SuperTip = "设置公文大标题，规范为二号方正小标宋简体，居中。\r\n\r\n当前方案：" + preset.DisplayName + "\r\n当前字体：" + (iniTitle != null ? iniTitle.Name : "未设置");
            btnNormal.SuperTip = "设置所选段落为公文正文（首行缩进2字符、两端对齐、固定行距、保留西文 Times New Roman）。\r\n\r\n当前方案：" + preset.DisplayName + "\r\n当前字体：" + (iniNormal != null ? iniNormal.Name : "未设置") + " " + (iniNormal != null ? iniNormal.SizeInPoints.ToString() : "") + "pt";
            btnHead.ScreenTip = "设置所选文字为: " + (iniHead != null ? iniHead.Name : "?") + " " + (iniHead != null ? iniHead.SizeInPoints : 0) + "pt";
            btnName.ScreenTip = "设置所选文字为: " + (iniName != null ? iniName.Name : "?") + " " + (iniName != null ? iniName.SizeInPoints : 0) + "pt";
            btnFoot.ScreenTip = "设置所选文字为: " + (iniFoot != null ? iniFoot.Name : "?") + " " + (iniFoot != null ? iniFoot.SizeInPoints : 0) + "pt";

            if (mnuPreset != null)
            {
                string runMode = PresetService.Current.IsPortableMode ? "便携模式" : "标准模式";
                mnuPreset.SuperTip = "当前方案：" + preset.DisplayName + "\r\n序号模式：" + modeLabel +
                    "\r\n运行模式：" + runMode + "\r\n配置文件：" + PresetService.Current.StorePath;
            }
            if (btnPresetAgency != null)
            {
                btnPresetAgency.Label = string.Equals(preset.Id, FormatPreset.AgencyPracticeId, StringComparison.OrdinalIgnoreCase)
                    ? "✓ 机关实务版（二/三级加粗）"
                    : "机关实务版（二/三级加粗）";
            }
            if (btnPresetStrict != null)
            {
                btnPresetStrict.Label = string.Equals(preset.Id, FormatPreset.Gb9704StrictId, StringComparison.OrdinalIgnoreCase)
                    ? "✓ GB/T 9704 严格版（不加粗）"
                    : "GB/T 9704 严格版（不加粗）";
            }
            if (btnToggleNumberMode != null)
            {
                btnToggleNumberMode.Label = "序号模式：" + modeLabel + "（点击切换）";
            }

            mnuScript.Items.Clear();
            AppPreferences appPrefs = PresetService.Current.GetAppPreferences();
            if (appPrefs.VbaHistory == null || appPrefs.VbaHistory.Count == 0)
            {
                mnuScript.Visible = false;
                return;
            }
            foreach (string item in appPrefs.VbaHistory)
            {
                if (string.IsNullOrEmpty(item)) continue;
                string[] it = item.Split('|');
                if (it.Length < 2) continue;
                var btnVBAlist = this.Factory.CreateRibbonButton();
                btnVBAlist.Label = it[0];
                btnVBAlist.ScreenTip = PresetService.Current.ResolveUserPath(it[1]);
                btnVBAlist.Click += BtnVBAlist_Click;
                mnuScript.Items.Add(btnVBAlist);
            }
            mnuScript.Visible = true;
        }

        private Font FormatFontSize(Font font)
        {
            if (font == null) return null;
            float normalized = PresetService.NormalizePointSize(font.SizeInPoints);
            return new Font(font.Name, normalized, font.Style, GraphicsUnit.Point);
        }

        internal string GetDllPath()
        {
            string codeBase = System.Reflection.Assembly.GetExecutingAssembly().CodeBase;
            string fullPath = Uri.UnescapeDataString(new UriBuilder(codeBase).Path);
            return Path.GetDirectoryName(fullPath);
        }

        // ============ 关于组 ============
        private void btnXkonglong_Click(object sender, RibbonControlEventArgs e)
        {
            try { Process.Start("https://gw.xkonglong.com"); }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n请打开浏览器输入网址访问:\r\n https://gw.xkonglong.com");
            }
        }

        private void btnAbout_Click(object sender, RibbonControlEventArgs e)
        {
            using (var about = new AboutBox1())
            {
                if (about.ShowDialog() == DialogResult.OK) ReadSetting();
            }
        }

        private void btnEmail_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                string aVer = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version.ToString();
                Version oVer = System.Environment.OSVersion.Version;
                string appVer = System.Windows.Forms.Application.ProductName + System.Windows.Forms.Application.ProductVersion;
                string body = "%0d%0a%0d%0a以下我的系统环境信息,供您参考." + "\r\n当前 Windows Ver:" + oVer +
                              "\r\n当前程序版本 ver:" + appVer;
                Process.Start("mailto:xkonglong@qq.com?subject=关于小恐龙公文排版助手v" + aVer + "的意见反馈&body=" + body);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source,
                    "为发送反馈获取系统信息时出错", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnHelp_Click(object sender, RibbonControlEventArgs e)
        {
            try { Process.Start(PresetService.Current.GetAppPreferences().HelpUrls.OnlineHelp); }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n请打开浏览器输入网址访问:\r\n http://xkonglong.com/wordadd_help/");
            }
        }

        // ============ 功能区角标 ============
        private void group1_DialogLauncherClick(object sender, RibbonControlEventArgs e)
        {
            try { WordApp.Dialogs[MSWord.WdWordDialog.wdDialogFilePageSetup].Show(); }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        private void btnParagraphDialog_Click(object sender, RibbonControlEventArgs e)
        {
            try { WordApp.Dialogs[MSWord.WdWordDialog.wdDialogFormatParagraph].Show(); }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        // ============ 配置导入导出与占位提示 ============
        private void btnExportConfig_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                using (SaveFileDialog dialog = new SaveFileDialog())
                {
                    dialog.Title = "导出配置";
                    dialog.Filter = "配置文件 (*.json)|*.json|所有文件 (*.*)|*.*";
                    dialog.FileName = "公文排版配置.json";
                    if (dialog.ShowDialog() != DialogResult.OK) return;
                    PresetService.Current.ExportToFile(dialog.FileName);
                    MessageBox.Show("配置已导出：\r\n" + dialog.FileName, "小恐龙公文排版助手",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "导出配置时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnImportConfig_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                using (OpenFileDialog dialog = new OpenFileDialog())
                {
                    dialog.Title = "导入配置";
                    dialog.Filter = "配置文件 (*.json)|*.json|所有文件 (*.*)|*.*";
                    dialog.CheckFileExists = true;
                    if (dialog.ShowDialog() != DialogResult.OK) return;
                    PresetService.Current.ImportFromFile(dialog.FileName);
                    ReadSetting();
                    MessageBox.Show("配置已导入并合并。", "小恐龙公文排版助手",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "导入配置时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnOpenConfigDir_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                string dir = Path.GetDirectoryName(PresetService.Current.StorePath);
                if (string.IsNullOrEmpty(dir)) dir = PresetService.Current.DataRootDirectory;
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }
                if (!string.IsNullOrEmpty(dir))
                {
                    Process.Start("explorer.exe", "\"" + dir + "\"");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "打开配置目录时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void ShowPlannedFeatureNotice(string featureName)
        {
            MessageBox.Show("「" + featureName + "」功能将在后续阶段上线，敬请期待。", "小恐龙公文排版助手",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void PlannedFeature_Click(object sender, RibbonControlEventArgs e)
        {
            RibbonButton button = sender as RibbonButton;
            string featureName = (button != null && !string.IsNullOrEmpty(button.Label)) ? button.Label : "该功能";
            ShowPlannedFeatureNotice(featureName);
        }

        private void group3_DialogLauncherClick(object sender, RibbonControlEventArgs e)
        {
            try { WordApp.Dialogs[MSWord.WdWordDialog.wdDialogFormatFont].Show(); }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

    }
}