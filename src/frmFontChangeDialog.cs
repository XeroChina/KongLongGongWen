using Microsoft.Office.Interop.Word;
using System;
using System.Drawing.Text;
using System.Windows.Forms;
using System.Diagnostics;
using System.Drawing;
using 公文排版.Models;
using 公文排版.Services;

namespace 公文排版
{
    public partial class FrmFontChangeDialog : Form
    {
        private Microsoft.Office.Interop.Word.Application WordApp;

        public FrmFontChangeDialog()
        {
            InitializeComponent();
        }

        private void LoadFont(ComboBox combo)
        {
            if (combo == null) return;
            try
            {
                combo.BeginUpdate();
                combo.Items.Clear();
                using (var ifc = new InstalledFontCollection())
                {
                    foreach (FontFamily ff in ifc.Families)
                        combo.Items.Add(ff.Name);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine(ex.Message);
            }
            finally
            {
                combo.EndUpdate();
            }
        }

        /// <summary>
        /// 更改字母或数字的字体. numLetter 为 ^# 表示数字, ^$ 表示字母.
        /// </summary>
        private bool ChangeFont(string numLetter, string fontName)
        {
            WordApp.Selection.Find.ClearFormatting();
            WordApp.Selection.Find.Replacement.ClearFormatting();

            WordApp.Selection.Find.Text = numLetter;
            WordApp.Selection.Find.Forward = true;
            WordApp.Selection.Find.Wrap = WdFindWrap.wdFindContinue;
            WordApp.Selection.Find.Format = true;
            WordApp.Selection.Find.MatchByte = true;
            WordApp.Selection.Find.MatchCase = false;
            WordApp.Selection.Find.MatchWholeWord = false;
            WordApp.Selection.Find.CorrectHangulEndings = false;
            WordApp.Selection.Find.HanjaPhoneticHangul = false;
            WordApp.Selection.Find.MatchWildcards = false;
            WordApp.Selection.Find.MatchSoundsLike = false;
            WordApp.Selection.Find.MatchAllWordForms = false;

            WordApp.Selection.Find.Replacement.Text = "^&";
            WordApp.Selection.Find.Replacement.Font.NameAscii = fontName;

            bool ok = WordApp.Selection.Find.Execute(Replace: WdReplace.wdReplaceAll);

            WordApp.Selection.Find.ClearFormatting();
            WordApp.Selection.Find.Replacement.ClearFormatting();
            return ok;
        }

        private void FrmFontChangeDialog_Load(object sender, EventArgs e)
        {
            try
            {
                WordApp = Globals.ThisAddIn.Application;
                LoadFont(cobLetter);
                LoadFont(cobNumber);
                LoadFont(cobFont2);
                LoadFont(cobFont1);

                string letterFont = PresetService.Current.GetActivePreset().LatinFontName;
                if (!string.IsNullOrEmpty(letterFont)) cobLetter.Text = letterFont;
                string numberFont = PresetService.Current.GetActivePreset().NumberFontName;
                if (!string.IsNullOrEmpty(numberFont)) cobNumber.Text = numberFont;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("FrmFontChangeDialog_Load: " + ex.Message);
            }
        }

        private void ChkNumber_CheckedChanged(object sender, EventArgs e)
        {
            btnOK.Enabled = chkboxFont.Checked || chkNumber.Checked || chkLetter.Checked;
            cobNumber.Enabled = chkNumber.Checked;
        }

        private void ChkLetter_CheckedChanged(object sender, EventArgs e)
        {
            btnOK.Enabled = chkboxFont.Checked || chkNumber.Checked || chkLetter.Checked;
            cobLetter.Enabled = chkLetter.Checked;
        }

        private void ChkboxFont_CheckedChanged(object sender, EventArgs e)
        {
            btnOK.Enabled = chkboxFont.Checked || chkNumber.Checked || chkLetter.Checked;
            cobFont1.Enabled = chkboxFont.Checked;
            cobFont2.Enabled = chkboxFont.Checked;
        }

        private void BtnOK_Click(object sender, EventArgs e)
        {
            if (WordApp == null) return;
            try
            {
                string oldFont = cobFont1.Text != null ? cobFont1.Text.Trim() : string.Empty;
                string newFont = cobFont2.Text != null ? cobFont2.Text.Trim() : string.Empty;
                string numFont = cobNumber.Text != null ? cobNumber.Text.Trim() : string.Empty;
                string letterFont = cobLetter.Text != null ? cobLetter.Text.Trim() : string.Empty;

                if (chkboxFont.Checked)
                {
                    if (string.IsNullOrEmpty(oldFont))
                    {
                        MessageBox.Show("请选择或者输入被替换字体的名称!", this.Text);
                        return;
                    }
                    if (string.IsNullOrEmpty(newFont))
                    {
                        MessageBox.Show("请选择或者输入要替换字体的名称!", this.Text);
                        return;
                    }
                }
                if (chkNumber.Checked && string.IsNullOrEmpty(numFont))
                {
                    MessageBox.Show("未指定数字字体!", this.Text);
                    return;
                }
                if (chkLetter.Checked && string.IsNullOrEmpty(letterFont))
                {
                    MessageBox.Show("未指定字母字体!", this.Text);
                    return;
                }

                string status = string.Empty;
                WordTransaction.Run(WordApp, "公文:字体更改", delegate
                {
                    Document doc = WordApp.ActiveDocument;
                    if (chkboxFont.Checked)
                    {
                        FontAuditService.ReplaceFont(doc, oldFont, newFont, false, true, 0f);
                        status = oldFont + " 已改为: " + newFont;
                    }

                    FormatPreset preset = PresetService.Current.GetActivePreset();
                    if (chkNumber.Checked)
                    {
                        FontAuditService.ReplaceAsciiCharTypeFont(doc, "^#", numFont, true);
                        preset.NumberFontName = numFont;
                        status += " 数字字体改为: " + numFont;
                    }

                    if (chkLetter.Checked)
                    {
                        FontAuditService.ReplaceAsciiCharTypeFont(doc, "^$", letterFont, true);
                        preset.LatinFontName = letterFont;
                        status += " 字母字体改为: " + letterFont;
                    }
                });

                PresetService.Current.Save();
                if (Globals.Ribbons.Ribbon1 != null)
                {
                    Globals.Ribbons.Ribbon1.ReadSetting();
                }

                WordApp.StatusBar = status;
                this.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source,
                    "设置字体时出错", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void CobFont1_HelpRequested(object sender, HelpEventArgs hlpevent)
        {
            Help.ShowPopup((Control)sender, "选择要更改的字体,如果本机不含该字体,也可以直接输入该字体正确的名称.", hlpevent.MousePos);
        }

        private void FrmFontChangeDialog_HelpButtonClicked(object sender, System.ComponentModel.CancelEventArgs e)
        {
            Help.ShowPopup(this, "点击帮助按钮后,再点击不懂的地方或控件,可以获得帮助.", MousePosition);
        }

        private void CobFont2_HelpRequested(object sender, HelpEventArgs hlpevent)
        {
            Help.ShowPopup((Control)sender, "在这里选择要替换的字体,你也可以输入字体的部分名称,助手会帮你找到类似字体.", hlpevent.MousePos);
        }

        private void CobNumber_HelpRequested(object sender, HelpEventArgs hlpevent)
        {
            Help.ShowPopup((Control)sender, "在这里指定数字要使用的字体,你可以输入字体的部分名称,助手会帮你找到类似字体", hlpevent.MousePos);
        }

        private void CobLetter_HelpRequested(object sender, HelpEventArgs hlpevent)
        {
            Help.ShowPopup((Control)sender, "在这里指定字母要使用的字体,你可以输入字体的部分名称,助手会帮你找到类似字体", hlpevent.MousePos);
        }

        private void ChkLetter_HelpRequested(object sender, HelpEventArgs hlpevent)
        {
            Help.ShowPopup((Control)sender, "要更改字母字体,请勾选此处", hlpevent.MousePos);
        }

        private void ChkNumber_HelpRequested(object sender, HelpEventArgs hlpevent)
        {
            Help.ShowPopup((Control)sender, "要更改数字字体,请勾选此处", hlpevent.MousePos);
        }

        private void ChkboxFont_HelpRequested(object sender, HelpEventArgs hlpevent)
        {
            Help.ShowPopup((Control)sender, "要替换指定的字体,请勾选此处", hlpevent.MousePos);
        }
    }
}