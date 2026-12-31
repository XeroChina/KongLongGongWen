using System;
using System.Text;
using System.Windows.Forms;
using 公文排版.Services;

namespace 公文排版
{
    /// <summary>Task B1 一键智能排版预览窗体：展示要素识别摘要与可选排版步骤。</summary>
    public partial class frmAutoFormatPreview : Form
    {
        public AutoFormatOptions Options { get; private set; }

        public frmAutoFormatPreview(string presetName, DocumentParseSummary summary, AutoFormatOptions initialOptions)
        {
            InitializeComponent();
            this.Options = initialOptions ?? new AutoFormatOptions();
            this.lblPreset.Text = "当前排版方案：" + (string.IsNullOrEmpty(presetName) ? "机关实务版" : presetName);
            this.txtSummary.Text = BuildSummaryText(summary);
            ApplyOptionsToControls(this.Options);
        }

        private void ApplyOptionsToControls(AutoFormatOptions options)
        {
            chkPageSetup.Checked = options.ApplyPageSetup;
            chkRemoveEmpty.Checked = options.RemoveEmptyLines;
            chkNormalizeBreaks.Checked = options.NormalizeLineBreaks;
            chkConvertPunctuation.Checked = options.ConvertEnglishPunctuation;
            chkUnifyLatin.Checked = options.UnifyLatinFont;
            chkApplyStyles.Checked = options.ApplyElementStyles;
        }

        private AutoFormatOptions ReadOptionsFromControls()
        {
            AutoFormatOptions options = new AutoFormatOptions();
            options.ApplyPageSetup = chkPageSetup.Checked;
            options.RemoveEmptyLines = chkRemoveEmpty.Checked;
            options.NormalizeLineBreaks = chkNormalizeBreaks.Checked;
            options.ConvertEnglishPunctuation = chkConvertPunctuation.Checked;
            options.UnifyLatinFont = chkUnifyLatin.Checked;
            options.ApplyElementStyles = chkApplyStyles.Checked;
            return options;
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            this.Options = ReadOptionsFromControls();
        }

        private static string BuildSummaryText(DocumentParseSummary summary)
        {
            if (summary == null) return "未识别到可排版内容。";

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("主标题：" + summary.MainTitleCount + "    副标题：" + summary.SubTitleCount + "    主送机关：" + summary.AddresseeCount);
            sb.AppendLine("一级标题：" + summary.Heading1Count + "    二级标题：" + summary.Heading2Count);
            sb.AppendLine("三级标题：" + summary.Heading3Count + "    四级标题：" + summary.Heading4Count + "（段内标题合计：" + summary.InlineHeadingCount + "）");
            sb.AppendLine("正文段落：" + summary.BodyCount + "    附件说明：" + summary.AttachmentNoteCount);
            sb.AppendLine("落款机关：" + summary.ClosingOrgCount + "    成文日期：" + summary.ClosingDateCount);
            sb.AppendLine("待清理空行：" + summary.EmptyLineCount + "    软回车：" + summary.SoftBreakCount);
            sb.AppendLine("疑似英文标点：" + summary.EnglishPunctuationCount + " 处");
            return sb.ToString();
        }
    }
}
