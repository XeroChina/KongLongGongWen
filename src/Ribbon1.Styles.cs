using System;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using Microsoft.Office.Tools.Ribbon;
using 公文排版.Models;
using 公文排版.Services;

namespace 公文排版
{
    public partial class Ribbon1
    {
        private void clearCustomStyles()
        {
            try
            {
                foreach (MSWord.Style sy in WordApp.ActiveDocument.Styles)
                {
                    if (!sy.BuiltIn) sy.Delete();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "清理自定义样式时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void ConfigureStyleFont(MSWord.Style style, FontSpec spec, FormatPreset preset)
        {
            style.Font.NameFarEast = spec.Name;
            style.Font.NameAscii = preset.LatinFontName;
            style.Font.NameOther = preset.LatinFontName;
            style.Font.Size = PresetService.NormalizePointSize(spec.SizePt);
            style.Font.Bold = spec.Bold ? 1 : 0;
            style.Font.Italic = spec.Italic ? 1 : 0;
        }

        private void creatCustomStyle()
        {
            try
            {
                FormatPreset preset = ActivePreset;
                bool t4, t3, t2, t1, t, th, ts;
                t4 = t3 = t2 = t1 = t = th = ts = false;
                foreach (MSWord.Style name in WordApp.ActiveDocument.Styles)
                {
                    switch (name.NameLocal)
                    {
                        case "公文:4级标题": t4 = true; break;
                        case "公文:3级标题": t3 = true; break;
                        case "公文:2级标题": t2 = true; break;
                        case "公文:1级标题": t1 = true; break;
                        case "公文:标题": th = true; break;
                        case "公文:正文": t = true; break;
                        case "公文:正文(缩进)": ts = true; break;
                    }
                }
                if (t4 && t3 && t2 && t1 && t && th && ts)
                {
                    System.Diagnostics.Debug.WriteLine("公文样式已存在!");
                    return;
                }

                MSWord.ListTemplate myTemplate;
                MSWord.Style syT4, syT3, syT2, syT1, sy, syTh, sys;

                if (!t4)
                {
                    syT4 = WordApp.ActiveDocument.Styles.Add("公文:4级标题", MSWord.WdStyleType.wdStyleTypeParagraph);
                    syT4.set_BaseStyle("");
                    ConfigureStyleFont(syT4, preset.Heading4, preset);
                    syT4.ParagraphFormat.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevel4;
                    syT4.ParagraphFormat.LeftIndent = 0;
                    syT4.ParagraphFormat.CharacterUnitFirstLineIndent = preset.TitleIndentChars;
                    syT4.ParagraphFormat.SpaceBefore = 0;
                    syT4.ParagraphFormat.SpaceAfter = 0;
                    if (preset.UseFixedLineSpacing && preset.LineSpacingPt > 0)
                    {
                        syT4.ParagraphFormat.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                        syT4.ParagraphFormat.LineSpacing = preset.LineSpacingPt;
                    }

                    if (preset.NumberingMode == TitleNumberingMode.WordList)
                    {
                        myTemplate = WordApp.ActiveDocument.ListTemplates.Add();
                        myTemplate.ListLevels[1].NumberFormat = "（%1）";
                        myTemplate.ListLevels[1].TrailingCharacter = MSWord.WdTrailingCharacter.wdTrailingNone;
                        myTemplate.ListLevels[1].TextPosition = 0;
                        syT4.LinkToListTemplate(myTemplate);
                    }
                }

                if (!t3)
                {
                    syT3 = WordApp.ActiveDocument.Styles.Add("公文:3级标题", MSWord.WdStyleType.wdStyleTypeParagraph);
                    syT3.set_BaseStyle("");
                    ConfigureStyleFont(syT3, preset.Heading3, preset);
                    syT3.ParagraphFormat.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevel3;
                    syT3.ParagraphFormat.LeftIndent = 0;
                    syT3.ParagraphFormat.CharacterUnitFirstLineIndent = preset.TitleIndentChars;
                    syT3.ParagraphFormat.SpaceBefore = 0;
                    syT3.ParagraphFormat.SpaceAfter = 0;
                    if (preset.UseFixedLineSpacing && preset.LineSpacingPt > 0)
                    {
                        syT3.ParagraphFormat.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                        syT3.ParagraphFormat.LineSpacing = preset.LineSpacingPt;
                    }

                    if (preset.NumberingMode == TitleNumberingMode.WordList)
                    {
                        myTemplate = WordApp.ActiveDocument.ListTemplates.Add();
                        myTemplate.ListLevels[1].NumberFormat = "%1."; // 半角 U+002E，符合 GB/T 9704—2012
                        myTemplate.ListLevels[1].TrailingCharacter = MSWord.WdTrailingCharacter.wdTrailingNone;
                        myTemplate.ListLevels[1].TextPosition = 0;
                        syT3.LinkToListTemplate(myTemplate);
                    }
                }

                if (!t2)
                {
                    syT2 = WordApp.ActiveDocument.Styles.Add("公文:2级标题", MSWord.WdStyleType.wdStyleTypeParagraph);
                    syT2.set_BaseStyle("");
                    ConfigureStyleFont(syT2, preset.Heading2, preset);
                    syT2.ParagraphFormat.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevel2;
                    syT2.ParagraphFormat.LeftIndent = 0;
                    syT2.ParagraphFormat.CharacterUnitFirstLineIndent = preset.TitleIndentChars;
                    syT2.ParagraphFormat.SpaceBefore = 0;
                    syT2.ParagraphFormat.SpaceAfter = 0;
                    syT2.ParagraphFormat.KeepWithNext = -1;
                    if (preset.UseFixedLineSpacing && preset.LineSpacingPt > 0)
                    {
                        syT2.ParagraphFormat.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                        syT2.ParagraphFormat.LineSpacing = preset.LineSpacingPt;
                    }

                    if (preset.NumberingMode == TitleNumberingMode.WordList)
                    {
                        myTemplate = WordApp.ActiveDocument.ListTemplates.Add();
                        myTemplate.ListLevels[1].NumberStyle = MSWord.WdListNumberStyle.wdListNumberStyleSimpChinNum3;
                        myTemplate.ListLevels[1].NumberFormat = "（%1）";
                        myTemplate.ListLevels[1].TrailingCharacter = MSWord.WdTrailingCharacter.wdTrailingNone;
                        myTemplate.ListLevels[1].TextPosition = 0;
                        syT2.LinkToListTemplate(myTemplate);
                    }
                }

                if (!t1)
                {
                    syT1 = WordApp.ActiveDocument.Styles.Add("公文:1级标题", MSWord.WdStyleType.wdStyleTypeParagraph);
                    syT1.set_BaseStyle("");
                    ConfigureStyleFont(syT1, preset.Heading1, preset);
                    syT1.ParagraphFormat.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevel1;
                    syT1.ParagraphFormat.LeftIndent = 0;
                    syT1.ParagraphFormat.CharacterUnitFirstLineIndent = preset.TitleIndentChars;
                    syT1.ParagraphFormat.SpaceBefore = 0;
                    syT1.ParagraphFormat.SpaceAfter = 0;
                    syT1.ParagraphFormat.KeepWithNext = -1;
                    if (preset.UseFixedLineSpacing && preset.LineSpacingPt > 0)
                    {
                        syT1.ParagraphFormat.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                        syT1.ParagraphFormat.LineSpacing = preset.LineSpacingPt;
                    }

                    if (preset.NumberingMode == TitleNumberingMode.WordList)
                    {
                        myTemplate = WordApp.ActiveDocument.ListTemplates.Add();
                        myTemplate.ListLevels[1].NumberStyle = MSWord.WdListNumberStyle.wdListNumberStyleSimpChinNum3;
                        myTemplate.ListLevels[1].NumberFormat = "%1、";
                        myTemplate.ListLevels[1].TrailingCharacter = MSWord.WdTrailingCharacter.wdTrailingNone;
                        myTemplate.ListLevels[1].TextPosition = 0;
                        syT1.LinkToListTemplate(myTemplate);
                    }
                }

                if (!t)
                {
                    sy = WordApp.ActiveDocument.Styles.Add("公文:正文", MSWord.WdStyleType.wdStyleTypeParagraph);
                    sy.set_BaseStyle(MSWord.WdBuiltinStyle.wdStyleNormal);
                    ConfigureStyleFont(sy, preset.BodyText, preset);
                    sy.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphJustify;
                    sy.ParagraphFormat.SpaceBefore = 0;
                    sy.ParagraphFormat.SpaceAfter = 0;
                    if (preset.UseFixedLineSpacing && preset.LineSpacingPt > 0)
                    {
                        sy.ParagraphFormat.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                        sy.ParagraphFormat.LineSpacing = preset.LineSpacingPt;
                    }

                    int key = WordApp.BuildKeyCode(MSWord.WdKey.wdKeyAlt, MSWord.WdKey.wdKeyShift, MSWord.WdKey.wdKeyZ);
                    WordApp.KeyBindings.Add(MSWord.WdKeyCategory.wdKeyCategoryStyle, "公文:正文", key);
                }

                if (!ts)
                {
                    sys = WordApp.ActiveDocument.Styles.Add("公文:正文(缩进)", MSWord.WdStyleType.wdStyleTypeParagraph);
                    sys.set_BaseStyle(MSWord.WdBuiltinStyle.wdStyleNormal);
                    ConfigureStyleFont(sys, preset.BodyText, preset);
                    sys.ParagraphFormat.LeftIndent = 0;
                    sys.ParagraphFormat.CharacterUnitFirstLineIndent = preset.FirstLineIndentChars;
                    sys.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphJustify;
                    sys.ParagraphFormat.SpaceBefore = 0;
                    sys.ParagraphFormat.SpaceAfter = 0;
                    if (preset.UseFixedLineSpacing && preset.LineSpacingPt > 0)
                    {
                        sys.ParagraphFormat.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                        sys.ParagraphFormat.LineSpacing = preset.LineSpacingPt;
                    }

                    int key = WordApp.BuildKeyCode(MSWord.WdKey.wdKeyAlt, MSWord.WdKey.wdKeyShift, MSWord.WdKey.wdKeyS);
                    WordApp.KeyBindings.Add(MSWord.WdKeyCategory.wdKeyCategoryStyle, "公文:正文(缩进)", key);
                }

                if (!th)
                {
                    syTh = WordApp.ActiveDocument.Styles.Add("公文:标题", MSWord.WdStyleType.wdStyleTypeParagraph);
                    syTh.set_BaseStyle(MSWord.WdBuiltinStyle.wdStyleNormal);
                    ConfigureStyleFont(syTh, preset.DocTitle, preset);
                    syTh.ParagraphFormat.CharacterUnitFirstLineIndent = 0;
                    syTh.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphCenter;
                }
            }
            catch (Exception ex)
            {
                string err = ex.Message + " 比如指定了不存在的字体！请先运行“字体自检”或到“关于-高级功能”指定公文字体。\r\n\r\n" + ex.Source;
                MessageBox.Show(err, "新建公文样式时发生错误", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnStyle_Click(object sender, RibbonControlEventArgs e)
        {
            Cursor.Current = Cursors.WaitCursor;
            try
            {
                creatCustomStyle();
                WordApp.TaskPanes[MSWord.WdTaskPanes.wdTaskPaneFormatting].Visible = true;
                WordApp.ShowStylePreviews = true;
            }
            finally { Cursor.Current = Cursors.Default; }
        }

        private void btnStyleR_Click(object sender, RibbonControlEventArgs e)
        {
            Cursor.Current = Cursors.WaitCursor;
            try
            {
                WordApp.Selection.ClearFormatting();
                clearCustomStyles();
                creatCustomStyle();
                WordApp.TaskPanes[MSWord.WdTaskPanes.wdTaskPaneFormatting].Visible = true;
                WordApp.ShowStylePreviews = true;
            }
            finally { Cursor.Current = Cursors.Default; }
        }
    }
}
