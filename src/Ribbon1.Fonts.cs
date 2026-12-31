using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using MSWord = Microsoft.Office.Interop.Word;
using Microsoft.Office.Tools.Ribbon;
using 公文排版.Models;
using 公文排版.Services;

namespace 公文排版
{
    public partial class Ribbon1
    {
        /// <summary>
        /// 对指定 Word Range 应用字体规范，严格分离中文字体与西文/数字字体，并显式设置加粗/斜体状态（支持清除原加粗/斜体）。
        /// </summary>
        internal void ApplyFontSpec(MSWord.Range range, FontSpec spec, FormatPreset preset)
        {
            if (range == null || spec == null) return;
            string latin = (preset != null && !string.IsNullOrWhiteSpace(preset.LatinFontName))
                ? preset.LatinFontName
                : "Times New Roman";

            range.Font.NameFarEast = spec.Name;
            range.Font.NameAscii = latin;
            range.Font.NameOther = latin;
            range.Font.Size = PresetService.NormalizePointSize(spec.SizePt);
            range.Font.Bold = spec.Bold ? 1 : 0;
            range.Font.Italic = spec.Italic ? 1 : 0;
        }

        /// <summary>设置 Word 所选文字字体（保留给旧调用方，自动获得西文字体保护与加粗/斜体清除）</summary>
        internal void SetFont(Font myFont)
        {
            if (myFont == null) return;
            try
            {
                FontSpec spec = FontSpec.FromDrawingFont(myFont);
                ApplyFontSpec(WordApp.Selection.Range, spec, ActivePreset);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "设置字体时出错");
            }
        }

        private FontSpec GetHeadingSpec(FormatPreset preset, int level)
        {
            switch (level)
            {
                case 1: return preset.Heading1;
                case 2: return preset.Heading2;
                case 3: return preset.Heading3;
                case 4: return preset.Heading4;
                default: return preset.BodyText;
            }
        }

        private MSWord.WdOutlineLevel GetOutlineLevel(int level)
        {
            switch (level)
            {
                case 1: return MSWord.WdOutlineLevel.wdOutlineLevel1;
                case 2: return MSWord.WdOutlineLevel.wdOutlineLevel2;
                case 3: return MSWord.WdOutlineLevel.wdOutlineLevel3;
                case 4: return MSWord.WdOutlineLevel.wdOutlineLevel4;
                default: return MSWord.WdOutlineLevel.wdOutlineLevelBodyText;
            }
        }

        private void ApplyStandardParagraphFormat(MSWord.ParagraphFormat pf, FormatPreset preset, float firstLineIndentChars, bool justify, bool keepWithNext)
        {
            pf.LeftIndent = 0;
            pf.CharacterUnitLeftIndent = 0;
            pf.RightIndent = 0;
            pf.CharacterUnitRightIndent = 0;
            pf.FirstLineIndent = 0;
            pf.CharacterUnitFirstLineIndent = firstLineIndentChars;
            pf.SpaceBefore = 0;
            pf.SpaceAfter = 0;
            pf.SpaceBeforeAuto = 0;
            pf.SpaceAfterAuto = 0;
            if (justify)
            {
                pf.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphJustify;
            }
            if (preset.UseFixedLineSpacing && preset.LineSpacingPt > 0)
            {
                pf.LineSpacingRule = MSWord.WdLineSpacing.wdLineSpaceExactly;
                pf.LineSpacing = preset.LineSpacingPt;
            }
            pf.KeepWithNext = keepWithNext ? -1 : 0;
        }

        private void ApplyHeadingParagraph(int level, int startAt)
        {
            FormatPreset preset = ActivePreset;
            FontSpec spec = GetHeadingSpec(preset, level);
            MSWord.WdOutlineLevel outline = GetOutlineLevel(level);
            if (startAt <= 0) startAt = 1;

            if (preset.NumberingMode == TitleNumberingMode.WordList)
            {
                ApplyHeadingWithWordList(level, startAt, spec, outline, preset);
                return;
            }

            // 默认：纯文本序号 + 保留 OutlineLevel（跨 Word/WPS/OA 最稳妥）
            List<MSWord.Paragraph> targets = new List<MSWord.Paragraph>();
            foreach (MSWord.Paragraph p in WordApp.Selection.Paragraphs)
            {
                targets.Add(p);
            }

            int seq = startAt;
            foreach (MSWord.Paragraph p in targets)
            {
                try
                {
                    if (p.Range.ListFormat.ListType != MSWord.WdListType.wdListNoNumbering)
                    {
                        p.Range.ListFormat.RemoveNumbers(MSWord.WdNumberType.wdNumberAllNumbers);
                    }
                }
                catch
                {
                    // 忽略无列表属性的段落异常
                }

                MSWord.Range content = p.Range.Duplicate;
                if (content.End > content.Start)
                {
                    content.MoveEnd(MSWord.WdUnits.wdCharacter, -1); // 排除末尾段落标记 \r
                }

                string rawText = content.Text ?? string.Empty;
                int oldPrefixLen = TitleNumberingHelper.GetExistingPrefixLength(rawText);
                string newPrefix = TitleNumberingHelper.FormatPrefix(level, seq);
                seq++;

                if (oldPrefixLen > 0)
                {
                    MSWord.Range prefixRange = content.Duplicate;
                    prefixRange.SetRange(content.Start, content.Start + oldPrefixLen);
                    prefixRange.Text = newPrefix;
                }
                else
                {
                    MSWord.Range startRange = content.Duplicate;
                    startRange.Collapse(MSWord.WdCollapseDirection.wdCollapseStart);
                    startRange.Text = newPrefix;
                }

                // 重新获取更新后的段落正文区间（不含 \r）
                content = p.Range.Duplicate;
                if (content.End > content.Start)
                {
                    content.MoveEnd(MSWord.WdUnits.wdCharacter, -1);
                }

                p.Format.OutlineLevel = outline;
                ApplyStandardParagraphFormat(
                    p.Format,
                    preset,
                    preset.TitleIndentChars,
                    preset.JustifyBodyText,
                    level == 1 || level == 2);

                // 二至四级支持“段内标题”：句号及之前套用标题格式，句号后保持正文仿宋
                string updatedText = content.Text ?? string.Empty;
                int inlineLen = level >= 2 ? TitleNumberingHelper.FindInlineHeadingLength(updatedText) : -1;
                if (inlineLen > 0)
                {
                    MSWord.Range headRange = content.Duplicate;
                    headRange.SetRange(content.Start, content.Start + inlineLen);
                    ApplyFontSpec(headRange, spec, preset);

                    MSWord.Range bodyRange = content.Duplicate;
                    bodyRange.SetRange(content.Start + inlineLen, content.End);
                    ApplyFontSpec(bodyRange, preset.BodyText, preset);
                }
                else
                {
                    ApplyFontSpec(content, spec, preset);
                }
            }
        }

        private void ApplyHeadingWithWordList(int level, int startAt, FontSpec spec, MSWord.WdOutlineLevel outline, FormatPreset preset)
        {
            MSWord.ListTemplate myTemplate = WordApp.ActiveDocument.ListTemplates.Add();
            myTemplate.ListLevels[1].TrailingCharacter = MSWord.WdTrailingCharacter.wdTrailingNone;
            myTemplate.ListLevels[1].TextPosition = 0;
            myTemplate.ListLevels[1].NumberPosition = 0;
            myTemplate.ListLevels[1].StartAt = startAt;

            switch (level)
            {
                case 1:
                    myTemplate.ListLevels[1].NumberStyle = MSWord.WdListNumberStyle.wdListNumberStyleSimpChinNum3;
                    myTemplate.ListLevels[1].NumberFormat = "%1、";
                    break;
                case 2:
                    myTemplate.ListLevels[1].NumberStyle = MSWord.WdListNumberStyle.wdListNumberStyleSimpChinNum3;
                    myTemplate.ListLevels[1].NumberFormat = "（%1）";
                    break;
                case 3:
                    myTemplate.ListLevels[1].NumberFormat = "%1."; // 半角 U+002E，符合 GB/T 9704—2012 条款 7.3.3
                    break;
                case 4:
                    myTemplate.ListLevels[1].NumberFormat = "（%1）";
                    break;
            }

            WordApp.Selection.Range.ListFormat.ApplyListTemplate(myTemplate);
            foreach (MSWord.Paragraph p in WordApp.Selection.Paragraphs)
            {
                p.Format.OutlineLevel = outline;
                ApplyStandardParagraphFormat(
                    p.Format,
                    preset,
                    preset.TitleIndentChars,
                    preset.JustifyBodyText,
                    level == 1 || level == 2);
                MSWord.Range content = p.Range.Duplicate;
                if (content.End > content.Start)
                {
                    content.MoveEnd(MSWord.WdUnits.wdCharacter, -1);
                }
                ApplyFontSpec(content, spec, preset);
            }
        }

        private void SetTitleFromMenu(object sender, int level)
        {
            try
            {
                int startAt = 1;
                RibbonButton btn = sender as RibbonButton;
                if (btn != null && btn.Tag != null)
                {
                    int parsed;
                    if (int.TryParse(btn.Tag.ToString(), out parsed) && parsed > 0)
                    {
                        startAt = parsed;
                    }
                }

                WordTransaction.Run(WordApp, "公文:设为" + level + "级标题", delegate
                {
                    ApplyHeadingParagraph(level, startAt);
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "设置标题格式时出错!",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void MnuTitle4_item_Click(object sender, RibbonControlEventArgs e)
        {
            SetTitleFromMenu(sender, 4);
        }

        private void MnuTitle3_item_Click(object sender, RibbonControlEventArgs e)
        {
            SetTitleFromMenu(sender, 3);
        }

        private void MnuTitle2_item_Click(object sender, RibbonControlEventArgs e)
        {
            SetTitleFromMenu(sender, 2);
        }

        private void MnuTitle1_item_Click(object sender, RibbonControlEventArgs e)
        {
            SetTitleFromMenu(sender, 1);
        }

        /// <summary>段内标题：仅将首个句号及之前文字套用对应标题字体（默认三级），句号后保持正文仿宋</summary>
        private void BtnInlineHeading_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                FormatPreset preset = ActivePreset;
                int handled = 0;
                int skipped = 0;

                WordTransaction.Run(WordApp, "公文:段内标题", delegate
                {
                    foreach (MSWord.Paragraph p in WordApp.Selection.Paragraphs)
                    {
                        MSWord.Range content = p.Range.Duplicate;
                        if (content.End > content.Start)
                        {
                            content.MoveEnd(MSWord.WdUnits.wdCharacter, -1);
                        }

                        string text = content.Text ?? string.Empty;
                        int inlineLen = TitleNumberingHelper.FindInlineHeadingLength(text);
                        if (inlineLen <= 0)
                        {
                            skipped++;
                            continue;
                        }

                        int detectedLevel = TitleNumberingHelper.DetectHeadingLevel(text);
                        if (detectedLevel <= 0 || detectedLevel == 1)
                        {
                            detectedLevel = 3; // 段内标题默认使用三级标题格式
                        }

                        FontSpec headSpec = GetHeadingSpec(preset, detectedLevel);
                        ApplyStandardParagraphFormat(p.Format, preset, preset.FirstLineIndentChars, preset.JustifyBodyText, false);

                        MSWord.Range headRange = content.Duplicate;
                        headRange.SetRange(content.Start, content.Start + inlineLen);
                        ApplyFontSpec(headRange, headSpec, preset);

                        MSWord.Range bodyRange = content.Duplicate;
                        bodyRange.SetRange(content.Start + inlineLen, content.End);
                        ApplyFontSpec(bodyRange, preset.BodyText, preset);
                        handled++;
                    }
                });

                if (handled == 0 && skipped > 0)
                {
                    WordApp.StatusBar = "未检测到“小标题。正文”格式的段落，请确认段内标题后有中文句号。";
                }
                else
                {
                    WordApp.StatusBar = "已设置 " + handled + " 个段内标题（仅句号前套用标题字体）。";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "设置段内标题时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void BtnNormal_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                FormatPreset preset = ActivePreset;
                WordTransaction.Run(WordApp, "公文:正文", delegate
                {
                    foreach (MSWord.Paragraph p in WordApp.Selection.Paragraphs)
                    {
                        try
                        {
                            if (p.Range.ListFormat.ListType != MSWord.WdListType.wdListNoNumbering)
                            {
                                p.Range.ListFormat.RemoveNumbers(MSWord.WdNumberType.wdNumberAllNumbers);
                            }
                        }
                        catch
                        {
                        }

                        p.Format.OutlineLevel = MSWord.WdOutlineLevel.wdOutlineLevelBodyText;
                        ApplyStandardParagraphFormat(
                            p.Format,
                            preset,
                            preset.FirstLineIndentChars,
                            preset.JustifyBodyText,
                            false);

                        MSWord.Range content = p.Range.Duplicate;
                        if (content.End > content.Start)
                        {
                            content.MoveEnd(MSWord.WdUnits.wdCharacter, -1);
                        }
                        ApplyFontSpec(content, preset.BodyText, preset);
                    }
                });
                WordApp.StatusBar = "已应用正文格式：" + preset.BodyText.Name + " " + preset.BodyText.SizePt + "pt，首行缩进" + preset.FirstLineIndentChars + "字符。";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "设置正文格式时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnTitleHei_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                FormatPreset preset = ActivePreset;
                WordTransaction.Run(WordApp, "公文:主标题", delegate
                {
                    ApplyFontSpec(WordApp.Selection.Range, preset.DocTitle, preset);
                    WordApp.Selection.ParagraphFormat.CharacterUnitFirstLineIndent = 0;
                    WordApp.Selection.ParagraphFormat.FirstLineIndent = 0;
                    WordApp.Selection.ParagraphFormat.LeftIndent = 0;
                    WordApp.Selection.ParagraphFormat.Alignment = MSWord.WdParagraphAlignment.wdAlignParagraphCenter;
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "设置公文标题时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnHead_Click(object sender, RibbonControlEventArgs e)
        {
            WordTransaction.Run(WordApp, "公文:版头字体", delegate
            {
                ApplyFontSpec(WordApp.Selection.Range, ActivePreset.HeaderElement, ActivePreset);
            });
        }

        private void btnName_Click(object sender, RibbonControlEventArgs e)
        {
            WordTransaction.Run(WordApp, "公文:签发人姓名", delegate
            {
                ApplyFontSpec(WordApp.Selection.Range, ActivePreset.SignerName, ActivePreset);
            });
        }

        private void btnFoot_Click(object sender, RibbonControlEventArgs e)
        {
            WordTransaction.Run(WordApp, "公文:版记字体", delegate
            {
                ApplyFontSpec(WordApp.Selection.Range, ActivePreset.BanjiText, ActivePreset);
            });
        }

        private void btnUnderDot_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                WordTransaction.Run(WordApp, "着重号", delegate
                {
                    if (WordApp.Selection.Font.EmphasisMark != MSWord.WdEmphasisMark.wdEmphasisMarkUnderSolidCircle)
                        WordApp.Selection.Font.EmphasisMark = MSWord.WdEmphasisMark.wdEmphasisMarkUnderSolidCircle;
                    else
                        WordApp.Selection.Font.EmphasisMark = MSWord.WdEmphasisMark.wdEmphasisMarkNone;
                });
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        private void btnHideFont_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                WordTransaction.Run(WordApp, "隐藏文字", delegate
                {
                    int hide = WordApp.Selection.Font.Hidden;
                    WordApp.Selection.Font.Hidden = hide == -1 ? 0 : -1;
                });
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        private void BtnFontChangeDialog_Click(object sender, RibbonControlEventArgs e)
        {
            using (FrmFontChangeDialog f = new FrmFontChangeDialog())
            {
                f.ShowDialog();
            }
        }

        private void btnFontFSgb2312_Click(object sender, RibbonControlEventArgs e)
        {
            FontSwitch("仿宋_GB2312", "仿宋", 0f);
        }

        private void btnFontFS_Click(object sender, RibbonControlEventArgs e)
        {
            FontSwitch("仿宋", "仿宋_GB2312", 0f);
        }

        private void btnFontFZFS2FS_Click(object sender, RibbonControlEventArgs e)
        {
            FontSwitch("方正仿宋_GBK", "仿宋", 0f);
        }

        private void btnFontFS2FZFS_Click(object sender, RibbonControlEventArgs e)
        {
            FontSwitch("仿宋", "方正仿宋_GBK", 0f);
        }

        private void btnFontKTgb2312_Click(object sender, RibbonControlEventArgs e)
        {
            FontSwitch("楷体_GB2312", "楷体", 0f);
        }

        private void btnFontKT_Click(object sender, RibbonControlEventArgs e)
        {
            FontSwitch("楷体", "楷体_GB2312", 0f);
        }

        private void btnFontFZKT2KT_Click(object sender, RibbonControlEventArgs e)
        {
            FontSwitch("方正楷体_GBK", "楷体", 0f);
        }

        private void btnFontKT2FZKT_Click(object sender, RibbonControlEventArgs e)
        {
            FontSwitch("楷体", "方正楷体_GBK", 0f);
        }

        private void btnFontBS2HT_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                WordTransaction.Run(WordApp, "公文:方正小标宋=>黑体", delegate
                {
                    MSWord.Document doc = WordApp.ActiveDocument;
                    FontAuditService.ReplaceFont(doc, "方正小标宋_GBK", "黑体", true, true, 0f);
                    FontAuditService.ReplaceFont(doc, "方正小标宋简体", "黑体", true, true, 0f);
                });
                WordApp.StatusBar = "已将方正小标宋（含页眉页脚与文本框）替换为黑体。";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "替换字体时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnFontHT2BS_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                int count = 0;
                WordTransaction.Run(WordApp, "公文:二号黑体=>方正小标宋", delegate
                {
                    // 仅替换 >= 20pt（二号及以上）的黑体主标题，避免误伤 16pt 三号一级标题
                    count = FontAuditService.ReplaceFont(WordApp.ActiveDocument, "黑体", "方正小标宋简体", true, true, 20f);
                });
                WordApp.StatusBar = "仅替换二号及以上黑体主标题（共 " + count + " 处），已保护三号一级标题。";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "替换字体时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void FontSwitch(string oldFont, string newFont, float minSizePt)
        {
            try
            {
                WordTransaction.Run(WordApp, "公文:" + oldFont + "=>" + newFont, delegate
                {
                    FontAuditService.ReplaceFont(WordApp.ActiveDocument, oldFont, newFont, true, true, minSizePt);
                });
                WordApp.StatusBar = string.Format("字体 {0} 已替换为 {1}（含页眉页脚与文本框）。", oldFont, newFont);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "替换字体时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void BtnPresetAgency_Click(object sender, RibbonControlEventArgs e)
        {
            FormatPreset preset = PresetService.Current.SwitchPreset(FormatPreset.AgencyPracticeId);
            ReadSetting();
            WordApp.StatusBar = "已切换至方案：" + preset.DisplayName + "（二级楷体加粗、三级仿宋加粗）。";
        }

        private void BtnPresetStrict_Click(object sender, RibbonControlEventArgs e)
        {
            FormatPreset preset = PresetService.Current.SwitchPreset(FormatPreset.Gb9704StrictId);
            ReadSetting();
            WordApp.StatusBar = "已切换至方案：" + preset.DisplayName + "（二/三级标题不加粗）。";
        }

        private void BtnToggleNumberMode_Click(object sender, RibbonControlEventArgs e)
        {
            TitleNumberingMode next = ActivePreset.NumberingMode == TitleNumberingMode.PlainText
                ? TitleNumberingMode.WordList
                : TitleNumberingMode.PlainText;
            PresetService.Current.SetNumberingMode(next);
            ReadSetting();
            WordApp.StatusBar = "标题序号模式已切换为：" + (next == TitleNumberingMode.PlainText ? "纯文本序号（推荐）" : "Word 自动编号");
        }

        private void BtnFontCheck_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                FormatPreset preset = ActivePreset;
                List<MissingFontInfo> missing = FontAuditService.CheckPresetFonts(preset);
                string msg = FontAuditService.BuildDiagnosticSummary(preset, missing);
                MessageBox.Show(msg, "本机公文字体自检",
                    MessageBoxButtons.OK,
                    missing.Count == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "字体自检失败",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnSubTitle_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                QuickToolsService.ApplySubTitle(WordApp, ActivePreset, ApplyFontSpec);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n\r\n" + ex.Source, "设置公文副标题时出错",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void btnRenumber_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                bool selectionOnly;
                if (!TryGetOperationScope("纯文本序号智能顺号", out selectionOnly)) return;
                NumberingService.RenumberDocumentOrSelection(WordApp, selectionOnly);
            }
            catch (Exception ex) { ShowQuickToolError("纯文本序号智能顺号", ex); }
        }

        private void btnTitleSmartWrap_Click(object sender, RibbonControlEventArgs e)
        {
            try { TitleWrapService.ApplySmartTitleWrap(WordApp, ActivePreset); }
            catch (Exception ex) { ShowQuickToolError("主标题智能分行", ex); }
        }
    }
}
