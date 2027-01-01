using System;
using System.Drawing;
using Microsoft.Office.Tools.Ribbon;

namespace 公文排版
{
    partial class Ribbon1 : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// 必需的设计器变量。
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public Ribbon1()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

        /// <summary> 
        /// 清理所有正在使用的资源。
        /// </summary>
        /// <param name="disposing">如果应释放托管资源，为 true；否则为 false。</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region 组件设计器生成的代码

        /// <summary>
        /// CPAHelper 风格 7 组 3 行网格 Ribbon：每组 1 个大按钮 + N 列严格 3 行小按钮。
        /// </summary>
        private void InitializeComponent()
        {
            RibbonDialogLauncher dlGroup1 = this.Factory.CreateRibbonDialogLauncher();
            RibbonDialogLauncher dlGroup3 = this.Factory.CreateRibbonDialogLauncher();
            RibbonDialogLauncher dlGroup6 = this.Factory.CreateRibbonDialogLauncher();
            RibbonDialogLauncher dlGroup5 = this.Factory.CreateRibbonDialogLauncher();

            this.tabXKl = this.Factory.CreateRibbonTab();

            // ==================== 组 1：版面 ====================
            this.group1 = this.Factory.CreateRibbonGroup();

            this.mnuAutoFormat = this.MakeMenu("mnuAutoFormat", "一键排版", "一键智能排版：识别公文要素并套用预设样式", global::公文排版.Properties.Resources.icon_auto_format_32);
            this.mnuAutoFormat.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnAutoFormatPlan = this.MakeButton("btnAutoFormatPlan", "一键智能排版...", "自动完成公文全文排版（先预览识别结果，再一键套用）", global::公文排版.Properties.Resources.icon_auto_format_32, this.btnAutoFormatPlan_Click);
            this.mnuAutoFormat.Items.Add(this.btnAutoFormatPlan);
            this.btnTitleSmartWrap = this.MakeButton("btnTitleSmartWrap", "主标题智能分行", "将当前主标题按梯形/菱形智能分行（软回车）", global::公文排版.Properties.Resources.icon_title_16, this.btnTitleSmartWrap_Click);
            this.mnuAutoFormat.Items.Add(this.btnTitleSmartWrap);

            this.mnuPageMargin = this.MakeMenu("mnuPageMargin", "边距设置", "页面边距、纸张方向与装订线设置", global::公文排版.Properties.Resources.icon_margin_16);
            this.btnPaper = this.MakeToggle("btnPaper", "页面设置窗体", "打开页面设置窗体", global::公文排版.Properties.Resources.icon_margin_16, this.btnPaper_Click);
            this.btnPaper.Description = "打开页面设置对话框";
            this.btnPaper.SuperTip = "切换显示公文助手页面设置面板";
            this.mnuPageMargin.Items.Add(this.btnPaper);
            this.mnuPageMargin.Items.Add(this.MakeSep());
            this.btnMarginOfficial = this.MakeButton("btnMarginOfficial", "公文边距", "应用标准公文页边距：上37mm、下35mm、左28mm、右26mm、页脚24.7mm（A4）", global::公文排版.Properties.Resources.icon_margin_16, this.btnMarginOfficial_Click);
            this.mnuPageMargin.Items.Add(this.btnMarginOfficial);
            this.btnMarginLetter = this.MakeButton("btnMarginLetter", "信函边距", "应用信函页边距：上27mm、下20mm、左28mm、右26mm（A4）", global::公文排版.Properties.Resources.icon_margin_16, this.btnMarginLetter_Click);
            this.mnuPageMargin.Items.Add(this.btnMarginLetter);
            this.btnMarginDefault = this.MakeButton("btnMarginDefault", "默认边距", "恢复 Word 默认页边距：上25.4mm、下25.4mm、左31.8mm、右31.8mm", global::公文排版.Properties.Resources.icon_margin_16, this.btnMarginDefault_Click);
            this.mnuPageMargin.Items.Add(this.btnMarginDefault);
            this.mnuPageMargin.Items.Add(this.MakeSep());
            this.btnPageOrientation = this.MakeButton("btnPageOrientation", "横纵向切换", "切换当前节页面横向/纵向", global::公文排版.Properties.Resources.icon_margin_16, this.btnPageOrientation_Click);
            this.mnuPageMargin.Items.Add(this.btnPageOrientation);
            this.btnInsertPaper = this.MakeButton("btnInsertPaper", "插入横页", "在当前页之后插入一个横向的A4页面", global::公文排版.Properties.Resources.icon_margin_16, this.btnInsertPaper_Click);
            this.mnuPageMargin.Items.Add(this.btnInsertPaper);
            this.btnInsertPortraitPage = this.MakeButton("btnInsertPortraitPage", "插入竖页", "在当前页之后插入竖向页面", global::公文排版.Properties.Resources.icon_margin_16, this.btnInsertPortraitPage_Click);
            this.mnuPageMargin.Items.Add(this.btnInsertPortraitPage);
            this.btnBindLine = this.MakeButton("btnBindLine", "插入装订线", "在页面左侧插入装订线", global::公文排版.Properties.Resources.icon_margin_16, this.BtnBindLine_Click);
            this.mnuPageMargin.Items.Add(this.btnBindLine);
            this.btnRemoveBindLine = this.MakeButton("btnRemoveBindLine", "删除装订线", "删除文档中由插件插入的装订线对象", global::公文排版.Properties.Resources.icon_margin_16, this.btnRemoveBindLine_Click);
            this.mnuPageMargin.Items.Add(this.btnRemoveBindLine);

            this.mnuIndent = this.MakeMenu("mnuIndent", "段落缩进", "段落缩进与顶格设置", global::公文排版.Properties.Resources.icon_indent_16);
            this.btnInsert2 = this.MakeButton("btnInsert2", "首行缩进2字符", "首行缩进2字符", global::公文排版.Properties.Resources.icon_indent_16, this.btnInsert2_Click);
            this.mnuIndent.Items.Add(this.btnInsert2);
            this.btnLeft = this.MakeButton("btnLeft", "段落顶格", "取消缩进和悬挂至文字顶格", global::公文排版.Properties.Resources.icon_indent_16, this.btnLeft_Click);
            this.mnuIndent.Items.Add(this.btnLeft);
            this.mnuIndent.Items.Add(this.MakeSep());
            this.btnIndentLeft1 = this.MakeButton("btnIndentLeft1", "左空1字", "左缩进1字符", global::公文排版.Properties.Resources.icon_indent_16, this.btnIndentLeft1_Click);
            this.mnuIndent.Items.Add(this.btnIndentLeft1);
            this.btnIndentLeft2 = this.MakeButton("btnIndentLeft2", "左空2字", "左缩进2字符", global::公文排版.Properties.Resources.icon_indent_16, this.btnIndentLeft2_Click);
            this.mnuIndent.Items.Add(this.btnIndentLeft2);
            this.btnIndentRight1 = this.MakeButton("btnIndentRight1", "右空1字", "右缩进1字符", global::公文排版.Properties.Resources.icon_indent_16, this.btnIndentRight1_Click);
            this.mnuIndent.Items.Add(this.btnIndentRight1);
            this.btnIndentRight2 = this.MakeButton("btnIndentRight2", "右空2字", "右缩进2字符", global::公文排版.Properties.Resources.icon_indent_16, this.btnIndentRight2_Click);
            this.mnuIndent.Items.Add(this.btnIndentRight2);
            this.btnIndentRight4 = this.MakeButton("btnIndentRight4", "右空4字", "右缩进4字符", global::公文排版.Properties.Resources.icon_indent_16, this.btnIndentRight4_Click);
            this.mnuIndent.Items.Add(this.btnIndentRight4);
            this.mnuIndent.Items.Add(this.MakeSep());
            this.btnParagraphDialog = this.MakeButton("btnParagraphDialog", "段落设置对话框...", "打开段落设置对话框", global::公文排版.Properties.Resources.icon_indent_16, this.btnParagraphDialog_Click);
            this.mnuIndent.Items.Add(this.btnParagraphDialog);

            this.mnuLineSpacing = this.MakeMenu("mnuLineSpacing", "段落行距", "段落行距设置", global::公文排版.Properties.Resources.icon_line_spacing_16);
            this.btnSpacingFixed28 = this.MakeButton("btnSpacingFixed28", "固定28磅", "固定行距28磅", global::公文排版.Properties.Resources.icon_line_spacing_16, this.btnSpacingFixed28_Click);
            this.mnuLineSpacing.Items.Add(this.btnSpacingFixed28);
            this.btnSpacingFixed2895 = this.MakeButton("btnSpacingFixed2895", "固定28.95磅", "固定行距28.95磅", global::公文排版.Properties.Resources.icon_line_spacing_16, this.btnSpacingFixed2895_Click);
            this.mnuLineSpacing.Items.Add(this.btnSpacingFixed2895);
            this.btnSpacingFixed12 = this.MakeButton("btnSpacingFixed12", "固定12磅", "固定行距12磅", global::公文排版.Properties.Resources.icon_line_spacing_16, this.btnSpacingFixed12_Click);
            this.mnuLineSpacing.Items.Add(this.btnSpacingFixed12);
            this.btnSpacingSingle = this.MakeButton("btnSpacingSingle", "单倍行距", "单倍行距", global::公文排版.Properties.Resources.icon_line_spacing_16, this.btnSpacingSingle_Click);
            this.mnuLineSpacing.Items.Add(this.btnSpacingSingle);
            this.btnSpacing12 = this.MakeButton("btnSpacing12", "1.2倍行距", "1.2倍行距", global::公文排版.Properties.Resources.icon_line_spacing_16, this.btnSpacing12_Click);
            this.mnuLineSpacing.Items.Add(this.btnSpacing12);
            this.btnSpacing15 = this.MakeButton("btnSpacing15", "1.5倍行距", "1.5倍行距", global::公文排版.Properties.Resources.icon_line_spacing_16, this.btnSpacing15_Click);
            this.mnuLineSpacing.Items.Add(this.btnSpacing15);
            this.btnSpacing2 = this.MakeButton("btnSpacing2", "2倍行距", "2倍行距", global::公文排版.Properties.Resources.icon_line_spacing_16, this.btnSpacing2_Click);
            this.mnuLineSpacing.Items.Add(this.btnSpacing2);
            this.btnSpacing25 = this.MakeButton("btnSpacing25", "2.5倍行距", "2.5倍行距", global::公文排版.Properties.Resources.icon_line_spacing_16, this.btnSpacing25_Click);
            this.mnuLineSpacing.Items.Add(this.btnSpacing25);

            this.group1.Items.Add(this.mnuAutoFormat);
            this.group1.Items.Add(this.mnuPageMargin);
            this.group1.Items.Add(this.mnuIndent);
            this.group1.Items.Add(this.mnuLineSpacing);
            this.group1.KeyTip = "B1";
            this.group1.Label = "版面";
            this.group1.Name = "group1";
            dlGroup1.ScreenTip = "打开页面设置对话框";
            this.group1.DialogLauncher = dlGroup1;
            this.group1.DialogLauncherClick += this.group1_DialogLauncherClick;

            // ==================== 组 2：层级与文字 ====================
            this.group3 = this.Factory.CreateRibbonGroup();

            this.btnNormal = this.MakeLargeButton("btnNormal", "正文格式", "设置所选段落为公文正文（仿宋3号、首行缩进2字符）", global::公文排版.Properties.Resources.icon_body_text_32, this.BtnNormal_Click);

            this.btnTitleHei = this.MakeButton("btnTitleHei", "公文主标", "设置公文大标题，二号方正小标宋简体，居中", global::公文排版.Properties.Resources.icon_title_16, this.btnTitleHei_Click);
            this.btnSubTitle = this.MakeButton("btnSubTitle", "公文副标", "设置公文副标题：三号楷体，默认居中；已居中时再次点击切换右对齐", global::公文排版.Properties.Resources.icon_subtitle_16, this.btnSubTitle_Click);
            this.btnInlineHeading = this.MakeButton("btnInlineHeading", "段内标题", "仅将段落首个中文句号及之前文字套用对应标题字体", global::公文排版.Properties.Resources.icon_inline_heading_16, this.BtnInlineHeading_Click);
            this.btnInlineHeading.ShowLabel = true;

            this.mnuTitle1 = this.MakeMenu("mnuTitle1", "一级 一、", "选中文字时设置标题序号和字体格式；未选中文字时只设置序号", global::公文排版.Properties.Resources.icon_title1_16);
            this.mnuTitle1.Dynamic = true;
            this.mnuTitle1.KeyTip = "1";
            this.mnuTitle2 = this.MakeMenu("mnuTitle2", "二级 （一）", "按当前序号模式设置二级标题", global::公文排版.Properties.Resources.icon_title2_16);
            this.mnuTitle2.Dynamic = true;
            this.mnuTitle2.KeyTip = "2";
            this.mnuTitle3 = this.MakeMenu("mnuTitle3", "三级 1.", "按当前序号模式设置三级标题", global::公文排版.Properties.Resources.icon_title3_16);
            this.mnuTitle3.Dynamic = true;
            this.mnuTitle3.KeyTip = "3";
            this.mnuTitle4 = this.MakeMenu("mnuTitle4", "四级 （1）", "按当前序号模式设置四级标题", global::公文排版.Properties.Resources.icon_title4_16);
            this.mnuTitle4.Dynamic = true;
            this.mnuTitle4.KeyTip = "4";

            this.btnRenumber = this.MakeButton("btnRenumber", "序号顺号", "自动顺排 1~4 级标题序号并纠正跳号重号", global::公文排版.Properties.Resources.icon_renumber_16, this.btnRenumber_Click);

            this.mnuStyle = this.MakeMenu("mnuStyle", "公文样式", "公文专用样式与常用字符格式", global::公文排版.Properties.Resources.icon_style_16);
            this.btnStyle = this.MakeButton("btnStyle", "公文样式面板", "生成公文专用样式并在样式面板中预览", global::公文排版.Properties.Resources.icon_style_16, this.btnStyle_Click);
            this.mnuStyle.Items.Add(this.btnStyle);
            this.btnStyleR = this.MakeButton("btnStyleR", "强制重建样式", "强制重建公文样式", global::公文排版.Properties.Resources.icon_style_16, this.btnStyleR_Click);
            this.mnuStyle.Items.Add(this.btnStyleR);
            this.mnuStyle.Items.Add(this.MakeSep());
            this.btnHead = this.MakeButton("btnHead", "三号黑体", "选定文字设为三号黑体", global::公文排版.Properties.Resources.icon_style_16, this.btnHead_Click);
            this.mnuStyle.Items.Add(this.btnHead);
            this.btnName = this.MakeButton("btnName", "三号楷体", "设置所选文字为三号楷体", global::公文排版.Properties.Resources.icon_style_16, this.btnName_Click);
            this.mnuStyle.Items.Add(this.btnName);
            this.btnFoot = this.MakeButton("btnFoot", "四号仿宋", "设置所选文字为四号仿宋", global::公文排版.Properties.Resources.icon_style_16, this.btnFoot_Click);
            this.mnuStyle.Items.Add(this.btnFoot);
            this.mnuStyle.Items.Add(this.MakeSep());
            this.btnNum2Txt = this.MakeButton("btnNum2Txt", "编号转文字", "将文档自动编号改为文字方式", global::公文排版.Properties.Resources.icon_style_16, this.BtnNum2Txt_Click);
            this.mnuStyle.Items.Add(this.btnNum2Txt);
            this.mnuStyle.Items.Add(this.MakeSep());
            this.btnClearFormat = this.MakeButton("btnClearFormat", "清除格式", "清除所选内容的字符与段落直接格式", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnClearFormat_Click);
            this.mnuStyle.Items.Add(this.btnClearFormat);
            this.mnuStyle.Items.Add(this.MakeSep());
            this.btnTitleSmartWrapStyle = this.MakeButton("btnTitleSmartWrapStyle", "主标题智能分行", "将当前主标题按梯形/菱形智能分行（软回车）", global::公文排版.Properties.Resources.icon_title_16, this.btnTitleSmartWrap_Click);
            this.mnuStyle.Items.Add(this.btnTitleSmartWrapStyle);

            this.group3.Items.Add(this.btnNormal);
            this.group3.Items.Add(this.btnTitleHei);
            this.group3.Items.Add(this.btnSubTitle);
            this.group3.Items.Add(this.btnInlineHeading);
            this.group3.Items.Add(this.mnuTitle1);
            this.group3.Items.Add(this.mnuTitle2);
            this.group3.Items.Add(this.mnuTitle3);
            this.group3.Items.Add(this.mnuTitle4);
            this.group3.Items.Add(this.btnRenumber);
            this.group3.Items.Add(this.mnuStyle);
            this.group3.Label = "层级与文字";
            this.group3.Name = "group3";
            dlGroup3.ScreenTip = "打开字体设置对话框";
            this.group3.DialogLauncher = dlGroup3;
            this.group3.DialogLauncherClick += this.group3_DialogLauncherClick;

            // ==================== 组 3：公文部件 ====================
            this.group4 = this.Factory.CreateRibbonGroup();

            this.mnuRedHeader = this.MakeMenu("mnuRedHeader", "红头向导", "插入红头与发文机关", global::公文排版.Properties.Resources.icon_red_header_32);
            this.mnuRedHeader.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnHeadSingle = this.MakeButton("btnHeadSingle", "单行发文机关", "插入-单行发文机关", global::公文排版.Properties.Resources.icon_red_header_16, this.btnHeadSingle_Click);
            this.mnuRedHeader.Items.Add(this.btnHeadSingle);
            this.btnHeadMulti = this.MakeButton("btnHeadMulti", "联合发文机关", "插入-联合发文机关", global::公文排版.Properties.Resources.icon_red_header_16, this.btnHeadMulti_Click);
            this.mnuRedHeader.Items.Add(this.btnHeadMulti);
            this.mnuRedHeader.Items.Add(this.MakeSep());
            this.btnRedHeaderWizard = this.MakeButton("btnRedHeaderWizard", "可视化红头向导...", "可视化红头向导：版头、密级、签发人、发文字号与函线一键插入", global::公文排版.Properties.Resources.icon_red_header_16, this.btnRedHeaderWizard_Click);
            this.mnuRedHeader.Items.Add(this.btnRedHeaderWizard);

            this.mnuRedLine = this.MakeMenu("mnuRedLine", "公文函线", "插入红色间隔线与函线", global::公文排版.Properties.Resources.icon_red_line_16);
            this.btnLine1 = this.MakeButton("btnLine1", "普通红线", "插入红色间隔线(反线)", global::公文排版.Properties.Resources.icon_red_line_16, this.btnLine1_Click);
            this.mnuRedLine.Items.Add(this.btnLine1);
            this.btnLineH1 = this.MakeButton("btnLineH1", "函线(上沿)", "插入红色函线(上沿)", global::公文排版.Properties.Resources.icon_red_line_16, this.BtnLineH1_Click);
            this.mnuRedLine.Items.Add(this.btnLineH1);
            this.btnLineH2 = this.MakeButton("btnLineH2", "函线(下沿)", "插入红色函线(下沿)", global::公文排版.Properties.Resources.icon_red_line_16, this.BtnLineH2_Click);
            this.mnuRedLine.Items.Add(this.btnLineH2);
            this.mnuRedLine.Items.Add(this.MakeSep());
            this.btnRedLineStar = this.MakeButton("btnRedLineStar", "五角星函线", "插入居中五角星红色函线", global::公文排版.Properties.Resources.icon_red_line_16, this.btnRedLineStar_Click);
            this.mnuRedLine.Items.Add(this.btnRedLineStar);
            this.btnRedLineParty = this.MakeButton("btnRedLineParty", "党发函线", "插入党发函线（粗细双线）", global::公文排版.Properties.Resources.icon_red_line_16, this.btnRedLineParty_Click);
            this.mnuRedLine.Items.Add(this.btnRedLineParty);
            this.btnRedLineEqual = this.MakeButton("btnRedLineEqual", "等宽函线", "插入 156mm 等宽红色函线", global::公文排版.Properties.Resources.icon_red_line_16, this.btnRedLineEqual_Click);
            this.mnuRedLine.Items.Add(this.btnRedLineEqual);
            this.btnRedLineTopBottom = this.MakeButton("btnRedLineTopBottom", "上文武线", "插入上文武线（上粗下细）", global::公文排版.Properties.Resources.icon_red_line_16, this.btnRedLineTopBottom_Click);
            this.mnuRedLine.Items.Add(this.btnRedLineTopBottom);
            this.btnRedLineBottomTop = this.MakeButton("btnRedLineBottomTop", "下文武线", "插入下文武线（上细下粗）", global::公文排版.Properties.Resources.icon_red_line_16, this.btnRedLineBottomTop_Click);
            this.mnuRedLine.Items.Add(this.btnRedLineBottomTop);
            this.btnRedLineClear = this.MakeButton("btnRedLineClear", "清除函线", "清除文档内红色函线与版头边框", global::公文排版.Properties.Resources.icon_red_line_16, this.btnRedLineClear_Click);
            this.mnuRedLine.Items.Add(this.btnRedLineClear);

            this.mnuBanjiClosing = this.MakeMenu("mnuBanjiClosing", "版记落款", "插入版记、落款与日期", global::公文排版.Properties.Resources.icon_banji_16);
            this.btnFootSingle = this.MakeButton("btnFootSingle", "单行版记", "插入-单行版记线", global::公文排版.Properties.Resources.icon_banji_16, this.btnFootSingle_Click);
            this.mnuBanjiClosing.Items.Add(this.btnFootSingle);
            this.btnFootDouble = this.MakeButton("btnFootDouble", "双行版记", "插入-双行版记线", global::公文排版.Properties.Resources.icon_banji_16, this.btnFootDouble_Click);
            this.mnuBanjiClosing.Items.Add(this.btnFootDouble);
            this.btnDate = this.MakeButton("btnDate", "插入日期", "插入公文格式日期 例如:2017年1月12日", global::公文排版.Properties.Resources.icon_banji_16, this.btnDate_Click);
            this.mnuBanjiClosing.Items.Add(this.btnDate);
            this.mnuBanjiClosing.Items.Add(this.MakeSep());
            this.btnBanjiWizard = this.MakeButton("btnBanjiWizard", "可视化版记...", "可视化版记：编辑抄送/印发/日期并自动沉底", global::公文排版.Properties.Resources.icon_banji_16, this.btnBanjiWizard_Click);
            this.mnuBanjiClosing.Items.Add(this.btnBanjiWizard);
            this.btnClosingAlign = this.MakeButton("btnClosingAlign", "落款对齐", "按 GB/T 9704—2012 对齐落款机关与成文日期", global::公文排版.Properties.Resources.icon_banji_16, this.btnClosingAlign_Click);
            this.mnuBanjiClosing.Items.Add(this.btnClosingAlign);
            this.btnDateChinese = this.MakeButton("btnDateChinese", "中文大写日期", "插入中文大写成文日期", global::公文排版.Properties.Resources.icon_banji_16, this.btnDateChinese_Click);
            this.mnuBanjiClosing.Items.Add(this.btnDateChinese);

            this.glyFoot = this.MakeGallery("glyFoot", "插入页码", "插入公文格式页码", global::公文排版.Properties.Resources.icon_page_number_16, false);
            this.glyFoot.Description = "插入公文格式页码.";
            this.glyFoot.KeyTip = "#";
            this.glyFoot.ShowItemImage = false;
            this.glyFoot.ItemImageSize = new Size(16, 16);
            this.btnNumberCenter = this.MakeButton("btnNumberCenter", "居中", "每页居中显示— 1 —", global::公文排版.Properties.Resources.icon_page_number_16, this.btnNumberCenter_Click);
            this.glyFoot.Buttons.Add(this.btnNumberCenter);
            this.btnNumberRight = this.MakeButton("btnNumberRight", "居右", "每页居右显示— 1 —", global::公文排版.Properties.Resources.icon_page_number_16, this.BtnNumberRight_Click);
            this.glyFoot.Buttons.Add(this.btnNumberRight);
            this.btnNumberOutside = this.MakeButton("btnNumberOutside", "外侧", "每页外侧显示— 1 —", global::公文排版.Properties.Resources.icon_page_number_16, this.btnNumberOutside_Click);
            this.glyFoot.Buttons.Add(this.btnNumberOutside);
            this.btnNumberOnLocation = this.MakeButton("btnNumberOnLocation", "光标处", "在光标所在位置插入页码", global::公文排版.Properties.Resources.icon_page_number_16, this.BtnNumberOnLocation_Click);
            this.glyFoot.Buttons.Add(this.btnNumberOnLocation);
            this.btnNumberSkipCover = this.MakeButton("btnNumberSkipCover", "跳过封面编页", "插入外侧页码并跳过封面首页", global::公文排版.Properties.Resources.icon_page_number_16, this.btnNumberSkipCover_Click);
            this.glyFoot.Buttons.Add(this.btnNumberSkipCover);
            this.btnNumberLandscape = this.MakeButton("btnNumberLandscape", "横页页码适配", "为横向节独立设置页脚页码位置", global::公文排版.Properties.Resources.icon_page_number_16, this.btnNumberLandscape_Click);
            this.glyFoot.Buttons.Add(this.btnNumberLandscape);

            this.glySymbol = this.MakeGallery("glySymbol", "公文符号", "插入公文常用符号", global::公文排版.Properties.Resources.icon_symbol_16, false);
            this.glySymbol.ColumnCount = 4;
            this.glySymbol.ItemImageSize = new Size(16, 16);
            this.glySymbol.ShowItemImage = false;
            this.glySymbol.KeyTip = "@";
            this.glySymbol.Click += this.galSymbol_Click;
            this.btnSymbol_zkh = this.MakeButton("btnSymbol_zkh", "将 [] 替换为〔〕", "将 [] 替换为〔〕", global::公文排版.Properties.Resources.icon_symbol_16, this.btnSymbol_zkh_Click);
            this.glySymbol.Buttons.Add(this.btnSymbol_zkh);
            this.btnSymbol_hkh = this.MakeButton("btnSymbol_hkh", "将【】替换为〔〕", "将【】替换为〔〕", global::公文排版.Properties.Resources.icon_symbol_16, this.btnSymbol_hkh_Click);
            this.glySymbol.Buttons.Add(this.btnSymbol_hkh);
            this.btnSymbol_index = this.MakeButton("btnSymbol_index", "转换数字为带圈序号", "对选中数字转换为带圈序号,仅支持1-20.", global::公文排版.Properties.Resources.icon_symbol_16, this.BtnSymbol_index_Click);
            this.glySymbol.Buttons.Add(this.btnSymbol_index);
            AddSymbolItems();

            this.btnAttachmentNote = this.MakeButton("btnAttachmentNote", "附件说明", "按 GB/T 9704—2012 插入国标附件说明", global::公文排版.Properties.Resources.icon_attachment_16, this.btnAttachmentNote_Click);

            this.mnuSeal = this.MakeMenu("mnuSeal", "电子签章", "插入与管理电子印章", global::公文排版.Properties.Resources.icon_seal_16);
            this.btnInsertSignPicLink = this.MakeButton("btnInsertSignPicLink", "连接公章", "以连接方式插入公章图片(更安全)", global::公文排版.Properties.Resources.icon_seal_16, this.btnInsertSignPicLink_Click);
            this.btnInsertSignPicLink.SuperTip = "此方式插入的图片不会保存到文档中,分发给别人时,由于找不到公章图片的位置,将无法看到公章.";
            this.mnuSeal.Items.Add(this.btnInsertSignPicLink);
            this.btnInsertSignPicSave = this.MakeButton("btnInsertSignPicSave", "插入公章", "嵌入公章图片", global::公文排版.Properties.Resources.icon_seal_16, this.btnInsertSignPicSave_Click);
            this.btnInsertSignPicSave.SuperTip = "此方式插入的公章将被保存到文档中,会增加文档尺寸.";
            this.mnuSeal.Items.Add(this.btnInsertSignPicSave);
            this.mnuSeal.Items.Add(this.MakeSep());
            this.btnSealManager = this.MakeButton("btnSealManager", "印章管理", "管理常用电子印章与防误盖口令保护", global::公文排版.Properties.Resources.icon_seal_16, this.btnSealManager_Click);
            this.mnuSeal.Items.Add(this.btnSealManager);
            this.btnSealQuick = this.MakeButton("btnSealQuick", "常用印章", "快速插入选中的常用电子印章（受保护印章需输入口令）", global::公文排版.Properties.Resources.icon_seal_16, this.btnSealQuick_Click);
            this.mnuSeal.Items.Add(this.btnSealQuick);

            this.group4.Items.Add(this.mnuRedHeader);
            this.group4.Items.Add(this.mnuRedLine);
            this.group4.Items.Add(this.mnuBanjiClosing);
            this.group4.Items.Add(this.glyFoot);
            this.group4.Items.Add(this.glySymbol);
            this.group4.Items.Add(this.btnAttachmentNote);
            this.group4.Items.Add(this.mnuSeal);
            this.group4.Label = "公文部件";
            this.group4.Name = "group4";

            // ==================== 组 4：表格与图 ====================
            this.grpTableImage = this.Factory.CreateRibbonGroup();

            this.mnuTableFormat = this.MakeMenu("mnuTableFormat", "表格美化", "表格快速美化：标准网格表与三线表", global::公文排版.Properties.Resources.icon_table_format_32);
            this.mnuTableFormat.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.btnTableGrid = this.MakeButton("btnTableGrid", "标准网格表", "将表格设置为标准公文网格表（外框 1pt、内线 0.5pt）", global::公文排版.Properties.Resources.icon_table_format_16, this.btnTableGrid_Click);
            this.mnuTableFormat.Items.Add(this.btnTableGrid);
            this.btnTableThreeLine = this.MakeButton("btnTableThreeLine", "三线表", "将表格设置为三线表（顶底线 1.5pt、表头下线 0.75pt、无竖线）", global::公文排版.Properties.Resources.icon_table_format_16, this.btnTableThreeLine_Click);
            this.mnuTableFormat.Items.Add(this.btnTableThreeLine);

            this.btnTableRepeatHeader = this.MakeButton("btnTableRepeatHeader", "跨页表头", "设置表格跨页重复标题行并禁止单行跨页断行", global::公文排版.Properties.Resources.icon_table_header_16, this.btnTableRepeatHeader_Click);
            this.btnTableFitMargin = this.MakeButton("btnTableFitMargin", "撑满版心", "按当前节版心宽度自适应调整表格宽度", global::公文排版.Properties.Resources.icon_table_fit_16, this.btnTableFitMargin_Click);

            this.mnuImageTools = this.MakeMenu("mnuImageTools", "图片居中", "图片与图形对象工具", global::公文排版.Properties.Resources.icon_image_center_16);
            this.btnImageCenter = this.MakeButton("btnImageCenter", "图片居中", "清除图片缩进并居中，超宽图片按版心等比缩放", global::公文排版.Properties.Resources.icon_image_center_16, this.btnImageCenter_Click);
            this.mnuImageTools.Items.Add(this.btnImageCenter);
            this.mnuImageTools.Items.Add(this.MakeSep());

            this.mnuSelect = this.MakeMenu("mnuSelect", "选择对象", "快速选择文档中的对象", global::公文排版.Properties.Resources.icon_image_center_16);
            this.btnSelectSharp = this.MakeButton("btnSelectSharp", "选择所有非嵌入图形", "选择所有非嵌入式图形", global::公文排版.Properties.Resources.icon_image_center_16, this.BtnSelectSharp_Click);
            this.mnuSelect.Items.Add(this.btnSelectSharp);
            this.btnSelectTables = this.MakeButton("btnSelectTables", "选择所有表格", "选择所有表格", global::公文排版.Properties.Resources.icon_image_center_16, this.BtnSelectTables_Click);
            this.mnuSelect.Items.Add(this.btnSelectTables);
            this.btnSelectCurrentPage = this.MakeButton("btnSelectCurrentPage", "选择当前页", "选择当前页所有对象", global::公文排版.Properties.Resources.icon_image_center_16, this.btnSelectCurrentPage_Click);
            this.mnuSelect.Items.Add(this.btnSelectCurrentPage);
            this.btnSelectObject = this.MakeButton("btnSelectObject", "选择对象", "选择对象", global::公文排版.Properties.Resources.icon_image_center_16, this.btnSelectObject_Click);
            this.mnuSelect.Items.Add(this.btnSelectObject);
            this.mnuImageTools.Items.Add(this.mnuSelect);

            this.mnuConvert = this.MakeMenu("mnuConvert", "图形布局转换", "转换图形对象的环绕方式", global::公文排版.Properties.Resources.icon_image_center_16);
            this.mnuInLineSharp = this.MakeMenu("mnuInLineSharp", "嵌入型转浮动型", "将嵌入型图形转为浮动型", global::公文排版.Properties.Resources.icon_image_center_16);
            this.btnSharp2OnText = this.MakeButton("btnSharp2OnText", "转成上下型环绕", "将图形对象转为上下型环绕", global::公文排版.Properties.Resources.icon_image_center_16, this.btnSharp2OnText_Click);
            this.mnuInLineSharp.Items.Add(this.btnSharp2OnText);
            this.btnSharp2Wrapping = this.MakeButton("btnSharp2Wrapping", "转成四周型环绕", "将图形对象转为四周型环绕", global::公文排版.Properties.Resources.icon_image_center_16, this.btnSharp2Wrapping_Click);
            this.mnuInLineSharp.Items.Add(this.btnSharp2Wrapping);
            this.btnSharp2TopBonttom = this.MakeButton("btnSharp2TopBonttom", "转成衬于文字下方", "将图形对象转为衬于文字下方", global::公文排版.Properties.Resources.icon_image_center_16, this.btnSharp2TopBonttom_Click);
            this.mnuInLineSharp.Items.Add(this.btnSharp2TopBonttom);
            this.mnuConvert.Items.Add(this.mnuInLineSharp);
            this.btnSharp2Top = this.MakeButton("btnSharp2Top", "浮动型转嵌入型", "将浮动型图形转为嵌入型", global::公文排版.Properties.Resources.icon_image_center_16, this.btnSharp2Top_Click);
            this.mnuConvert.Items.Add(this.btnSharp2Top);
            this.mnuImageTools.Items.Add(this.mnuConvert);

            this.grpTableImage.Items.Add(this.mnuTableFormat);
            this.grpTableImage.Items.Add(this.btnTableRepeatHeader);
            this.grpTableImage.Items.Add(this.btnTableFitMargin);
            this.grpTableImage.Items.Add(this.mnuImageTools);
            this.grpTableImage.Label = "表格与图";
            this.grpTableImage.Name = "grpTableImage";

            // ==================== 组 5：审校定稿 ====================
            this.grpReview = this.Factory.CreateRibbonGroup();

            this.btnAuditPane = this.MakeLargeButton("btnAuditPane", "格式体检", "一键检查公文国标合规问题（侧边栏精确定位与一键修复）", global::公文排版.Properties.Resources.icon_audit_32, this.btnAuditPane_Click);

            this.mnuCleanFinal = this.MakeMenu("mnuCleanFinal", "清洁定稿", "定稿前清理与脱敏工具", global::公文排版.Properties.Resources.icon_clean_final_16);
            this.btnCleanFinalPlan = this.MakeButton("btnCleanFinalPlan", "一键清洁定稿", "一键完成定稿前清洁（默认全选清理项）", global::公文排版.Properties.Resources.icon_clean_final_16, this.btnCleanFinalPlan_Click);
            this.mnuCleanFinal.Items.Add(this.btnCleanFinalPlan);
            this.btnDesensitize = this.MakeButton("btnDesensitize", "脱敏清理...", "按需勾选清理批注、修订与隐私信息", global::公文排版.Properties.Resources.icon_clean_final_16, this.btnDesensitize_Click);
            this.mnuCleanFinal.Items.Add(this.btnDesensitize);
            this.mnuCleanFinal.Items.Add(this.MakeSep());
            this.mnuCharMarks = this.MakeMenu("mnuCharMarks", "字符标记", "着重号与隐藏文字", global::公文排版.Properties.Resources.icon_clean_final_16);
            this.btnUnderDot = this.MakeToggle("btnUnderDot", "着重号", "给选中文字添加或取消着重号", global::公文排版.Properties.Resources.icon_clean_final_16, this.btnUnderDot_Click);
            this.mnuCharMarks.Items.Add(this.btnUnderDot);
            this.btnHideFont = this.MakeToggle("btnHideFont", "隐藏文字", "隐藏或显示选中文字", global::公文排版.Properties.Resources.icon_clean_final_16, this.btnHideFont_Click);
            this.mnuCharMarks.Items.Add(this.btnHideFont);
            this.mnuCleanFinal.Items.Add(this.mnuCharMarks);

            this.mnuFontChange = this.MakeMenu("mnuFontChange", "字体更改", "字体互转与公文字体自检", global::公文排版.Properties.Resources.icon_font_change_16);
            this.btnFontFSgb2312 = this.MakeButton("btnFontFSgb2312", "仿宋_GB2312 转 仿宋", "将仿宋_GB2312字体替换为仿宋", global::公文排版.Properties.Resources.icon_font_change_16, this.btnFontFSgb2312_Click);
            this.mnuFontChange.Items.Add(this.btnFontFSgb2312);
            this.btnFontFS = this.MakeButton("btnFontFS", "仿宋 转 仿宋_GB2312", "将仿宋字体替换为仿宋_GB2312", global::公文排版.Properties.Resources.icon_font_change_16, this.btnFontFS_Click);
            this.mnuFontChange.Items.Add(this.btnFontFS);
            this.btnFontFZFS2FS = this.MakeButton("btnFontFZFS2FS", "方正仿宋 转 仿宋", "将方正仿宋替换为仿宋", global::公文排版.Properties.Resources.icon_font_change_16, this.btnFontFZFS2FS_Click);
            this.mnuFontChange.Items.Add(this.btnFontFZFS2FS);
            this.btnFontFS2FZFS = this.MakeButton("btnFontFS2FZFS", "仿宋 转 方正仿宋", "将仿宋替换为方正仿宋", global::公文排版.Properties.Resources.icon_font_change_16, this.btnFontFS2FZFS_Click);
            this.mnuFontChange.Items.Add(this.btnFontFS2FZFS);
            this.btnFontKTgb2312 = this.MakeButton("btnFontKTgb2312", "楷体_GB2312 转 楷体", "将楷体_GB2312字体替换为楷体", global::公文排版.Properties.Resources.icon_font_change_16, this.btnFontKTgb2312_Click);
            this.mnuFontChange.Items.Add(this.btnFontKTgb2312);
            this.btnFontKT = this.MakeButton("btnFontKT", "楷体 转 楷体_GB2312", "将楷体替换为楷体_GB2312", global::公文排版.Properties.Resources.icon_font_change_16, this.btnFontKT_Click);
            this.mnuFontChange.Items.Add(this.btnFontKT);
            this.btnFontFZKT2KT = this.MakeButton("btnFontFZKT2KT", "方正楷体 转 楷体", "将方正楷体替换为楷体", global::公文排版.Properties.Resources.icon_font_change_16, this.btnFontFZKT2KT_Click);
            this.mnuFontChange.Items.Add(this.btnFontFZKT2KT);
            this.btnFontKT2FZKT = this.MakeButton("btnFontKT2FZKT", "楷体 转 方正楷体", "将楷体替换为方正楷体", global::公文排版.Properties.Resources.icon_font_change_16, this.btnFontKT2FZKT_Click);
            this.mnuFontChange.Items.Add(this.btnFontKT2FZKT);
            this.btnFontBS2HT = this.MakeButton("btnFontBS2HT", "仿宋 转 黑体", "将仿宋替换为黑体", global::公文排版.Properties.Resources.icon_font_change_16, this.btnFontBS2HT_Click);
            this.mnuFontChange.Items.Add(this.btnFontBS2HT);
            this.btnFontHT2BS = this.MakeButton("btnFontHT2BS", "黑体 转 仿宋", "将黑体替换为仿宋", global::公文排版.Properties.Resources.icon_font_change_16, this.btnFontHT2BS_Click);
            this.mnuFontChange.Items.Add(this.btnFontHT2BS);
            this.mnuFontChange.Items.Add(this.MakeSep());
            this.btnFontChangeDialog = this.MakeButton("btnFontChangeDialog", "字体互转...", "打开字体互转对话框", global::公文排版.Properties.Resources.icon_font_change_16, this.BtnFontChangeDialog_Click);
            this.mnuFontChange.Items.Add(this.btnFontChangeDialog);
            this.mnuFontChange.Items.Add(this.MakeSep());
            this.btnFontCheck = this.MakeButton("btnFontCheck", "检测本机公文字体", "检查本机已安装的公文常用字体并给出替代建议", global::公文排版.Properties.Resources.icon_font_change_16, this.BtnFontCheck_Click);
            this.mnuFontChange.Items.Add(this.btnFontCheck);

            this.mnuCleanup = this.MakeMenu("mnuCleanup", "清理工具", "排版清理与标点转换工具", global::公文排版.Properties.Resources.icon_cleanup_16);
            this.btnFormatFullLine = this.MakeButton("btnFormatFullLine", "断行重排", "恢复不正确的换行", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatFullLine_Click);
            this.mnuCleanup.Items.Add(this.btnFormatFullLine);
            this.btnFormatR2N = this.MakeButton("btnFormatR2N", "换行符转回车", "将软回车转换为硬回车", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatR2N_Click);
            this.mnuCleanup.Items.Add(this.btnFormatR2N);
            this.btnFormatDelSpace = this.MakeButton("btnFormatDelSpace", "删除空白", "删除段落内的空格和制表符", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatDelSpace_Click);
            this.mnuCleanup.Items.Add(this.btnFormatDelSpace);
            this.btnFormatDelSelectSpace = this.MakeButton("btnFormatDelSelectSpace", "删除选区空白", "删除选定范围内的空格和制表符", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatDelSelectSpace_Click);
            this.mnuCleanup.Items.Add(this.btnFormatDelSelectSpace);
            this.btnFormatDelEmptyLine = this.MakeButton("btnFormatDelEmptyLine", "删除空行", "删除文档中的空行", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatDelEmptyLine_Click);
            this.mnuCleanup.Items.Add(this.btnFormatDelEmptyLine);
            this.btnFormatDelSelectEmptyLine = this.MakeButton("btnFormatDelSelectEmptyLine", "删除选区空行", "删除选定范围内的空行", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatDelSelectEmptyLine_Click);
            this.mnuCleanup.Items.Add(this.btnFormatDelSelectEmptyLine);
            this.btnFormatDelGraphic = this.MakeButton("btnFormatDelGraphic", "删除图形", "删除文档中的图形对象", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatDelGraphic_Click);
            this.mnuCleanup.Items.Add(this.btnFormatDelGraphic);
            this.btnFormatRemoveURL = this.MakeButton("btnFormatRemoveURL", "删除超链接", "删除文档中的超链接", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatRemoveURL_Click);
            this.mnuCleanup.Items.Add(this.btnFormatRemoveURL);
            this.btnFormatAddSpace = this.MakeButton("btnFormatAddSpace", "添加空格", "在中文与英文数字之间添加空格", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatAddSpace_Click);
            this.mnuCleanup.Items.Add(this.btnFormatAddSpace);
            this.btnFormatE2C = this.MakeButton("btnFormatE2C", "英文标点转中文", "将英文标点转换为中文标点", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatE2C_Click);
            this.mnuCleanup.Items.Add(this.btnFormatE2C);
            this.btnFormatC2E = this.MakeButton("btnFormatC2E", "中文标点转英文", "将中文标点转换为英文标点", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatC2E_Click);
            this.mnuCleanup.Items.Add(this.btnFormatC2E);
            this.btnFormatFrame2txt = this.MakeButton("btnFormatFrame2txt", "文本框转文字", "将文本框内容转为正文文字", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatFrame2txt_Click);
            this.mnuCleanup.Items.Add(this.btnFormatFrame2txt);
            this.btnFormatParaPage = this.MakeButton("btnFormatParaPage", "段落分页", "为所选段落设置段前分页", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnFormatParaPage_Click);
            this.mnuCleanup.Items.Add(this.btnFormatParaPage);
            this.mnuCleanup.Items.Add(this.MakeSep());
            this.btnHeadNoLine = this.MakeButton("btnHeadNoLine", "删除页眉横线", "删除页眉横线", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnHeadNoLine_Click);
            this.mnuCleanup.Items.Add(this.btnHeadNoLine);
            this.btnHeadDelete = this.MakeButton("btnHeadDelete", "删除页眉", "清空文档所有节的页眉内容并去除页眉横线", global::公文排版.Properties.Resources.icon_cleanup_16, this.BtnHeadDelete_Click);
            this.mnuCleanup.Items.Add(this.btnHeadDelete);
            this.mnuCleanup.Items.Add(this.MakeSep());
            this.btnCleanupPageBreak = this.MakeButton("btnCleanupPageBreak", "删除分页符", "删除范围/文档中的分页符", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnCleanupPageBreak_Click);
            this.mnuCleanup.Items.Add(this.btnCleanupPageBreak);
            this.btnCleanupSectionBreak = this.MakeButton("btnCleanupSectionBreak", "删除分节符", "删除范围/文档中的分节符（会合并页面设置）", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnCleanupSectionBreak_Click);
            this.mnuCleanup.Items.Add(this.btnCleanupSectionBreak);
            this.btnCleanupFooter = this.MakeButton("btnCleanupFooter", "删除页脚", "清空文档所有节的页脚内容（含页码域）并去除页脚边框", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnCleanupFooter_Click);
            this.mnuCleanup.Items.Add(this.btnCleanupFooter);
            this.btnCleanupImages = this.MakeButton("btnCleanupImages", "删除全部图片", "删除范围/文档中的全部图片", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnCleanupImages_Click);
            this.mnuCleanup.Items.Add(this.btnCleanupImages);
            this.btnCleanupTables = this.MakeButton("btnCleanupTables", "删除全部表格", "删除范围/文档中的全部表格", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnCleanupTables_Click);
            this.mnuCleanup.Items.Add(this.btnCleanupTables);
            this.btnCleanupCharts = this.MakeButton("btnCleanupCharts", "删除全部图表", "删除范围/文档中的全部图表", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnCleanupCharts_Click);
            this.mnuCleanup.Items.Add(this.btnCleanupCharts);
            this.btnCleanupTextFrames = this.MakeButton("btnCleanupTextFrames", "全文框转文字", "将全文文本框转为正文文字并删除原文本框", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnCleanupTextFrames_Click);
            this.mnuCleanup.Items.Add(this.btnCleanupTextFrames);

            this.grpReview.Items.Add(this.btnAuditPane);
            this.grpReview.Items.Add(this.mnuCleanFinal);
            this.grpReview.Items.Add(this.mnuFontChange);
            this.grpReview.Items.Add(this.mnuCleanup);
            this.grpReview.Label = "审校定稿";
            this.grpReview.Name = "grpReview";

            // ==================== 组 6：发布导出 ====================
            this.group6 = this.Factory.CreateRibbonGroup();

            this.glyBak = this.MakeGallery("glyBak", "导出副本", "生成其他格式的副本用于分享", global::公文排版.Properties.Resources.icon_export_32, true);
            this.glyBak.ItemImageSize = new Size(32, 32);
            this.glyBak.KeyTip = "E";
            this.glyBak.Click += this.GlyBak_Click;
            this.glyBak.ItemsLoading += this.GlyBak_ItemsLoading;
            this.btnSaveAsPDF = this.MakeButton("btnSaveAsPDF", "PDF", "导出为PDF", global::公文排版.Properties.Resources.icon_batch_pdf_16, this.btnSaveAsPDF_Click);
            this.btnSaveAsDoc = this.MakeButton("btnSaveAsDoc", "DOC", "导出为DOC", global::公文排版.Properties.Resources.icon_export_32, this.btnSaveAsDoc_Click);
            this.btnSaveAsPic = this.MakeButton("btnSaveAsPic", "PNG", "导出为PNG", global::公文排版.Properties.Resources.icon_export_32, this.btnSaveAsPic_Click);
            this.btnSaveAsJPG = this.MakeButton("btnSaveAsJPG", "JPG", "导出为JPG", global::公文排版.Properties.Resources.icon_export_32, this.BtnSaveAsJPG_Click);
            this.btnSaveAsPicAt = this.MakeButton("btnSaveAsPicAt", "当前页存图", "将当前页保存为图片", global::公文排版.Properties.Resources.icon_export_32, this.btnSaveAsPicAt_Click);
            this.btnSaveAsPicAt.Visible = false;
            this.glyBak.Buttons.Add(this.btnSaveAsPDF);
            this.glyBak.Buttons.Add(this.btnSaveAsDoc);
            this.glyBak.Buttons.Add(this.btnSaveAsPic);
            this.glyBak.Buttons.Add(this.btnSaveAsJPG);
            this.glyBak.Buttons.Add(this.btnSaveAsPicAt);
            AddExportItems();

            this.btnBatchPdf = this.MakeButton("btnBatchPdf", "批量转PDF", "批量将文件夹内的 Word 文档转换为 PDF（独立隐藏实例，不影响当前文档）", global::公文排版.Properties.Resources.icon_batch_pdf_16, this.btnBatchPdf_Click);
            this.btnBatchMerge = this.MakeButton("btnBatchMerge", "批量合并", "按列表顺序把多份文档合并为一个 .docx（分节拼接，保留各篇版式）", global::公文排版.Properties.Resources.icon_batch_merge_16, this.btnBatchMerge_Click);
            this.mnuBatchSplit = this.MakeMenu("mnuBatchSplit", "批量拆分", "按节拆分、按页拆分与选区另存", global::公文排版.Properties.Resources.icon_batch_split_16);
            this.btnSplitBySection = this.MakeButton("btnSplitBySection", "按节拆分", "按分节符将文档拆分为多个文档", global::公文排版.Properties.Resources.icon_batch_split_16, this.btnSplit_Click);
            this.mnuBatchSplit.Items.Add(this.btnSplitBySection);
            this.btnSplitByPage = this.MakeButton("btnSplitByPage", "按页拆分...", "将文档按每页拆分为独立 .docx", global::公文排版.Properties.Resources.icon_batch_split_16, this.btnSplitByPage_Click);
            this.mnuBatchSplit.Items.Add(this.btnSplitByPage);
            this.btnSplitSelection = this.MakeButton("btnSplitSelection", "选区另存...", "将当前选区另存为独立 .docx 文档", global::公文排版.Properties.Resources.icon_batch_split_16, this.btnSplitSelection_Click);
            this.mnuBatchSplit.Items.Add(this.btnSplitSelection);
            this.btnBatchToolbox = this.MakeButton("btnBatchToolbox", "智能归档/批量工具箱...", "智能重命名归档与批量转 PDF/排版/合并/拆分的统一工具箱", global::公文排版.Properties.Resources.icon_export_32, this.btnBatchToolbox_Click);
            this.mnuBatchSplit.Items.Add(this.btnBatchToolbox);

            this.mnuQuickPrint = this.MakeMenu("mnuQuickPrint", "快捷打印", "快捷打印：直接打印/打印当页/奇数页/偶数页", global::公文排版.Properties.Resources.icon_quick_print_16);
            this.btnPrintDirect = this.MakeButton("btnPrintDirect", "直接打印", "直接打印当前文档", global::公文排版.Properties.Resources.icon_quick_print_16, this.btnPrintDirect_Click);
            this.mnuQuickPrint.Items.Add(this.btnPrintDirect);
            this.btnPrintCurrentPage = this.MakeButton("btnPrintCurrentPage", "打印当页", "仅打印当前页", global::公文排版.Properties.Resources.icon_quick_print_16, this.btnPrintCurrentPage_Click);
            this.mnuQuickPrint.Items.Add(this.btnPrintCurrentPage);
            this.btnPrintOdd = this.MakeButton("btnPrintOdd", "打印奇数页", "仅打印奇数页", global::公文排版.Properties.Resources.icon_quick_print_16, this.btnPrintOdd_Click);
            this.mnuQuickPrint.Items.Add(this.btnPrintOdd);
            this.btnPrintEven = this.MakeButton("btnPrintEven", "打印偶数页", "仅打印偶数页", global::公文排版.Properties.Resources.icon_quick_print_16, this.btnPrintEven_Click);
            this.mnuQuickPrint.Items.Add(this.btnPrintEven);

            this.btnProtectDoc = this.MakeToggle("btnProtectDoc", "限制编辑", "限制文档编辑", global::公文排版.Properties.Resources.icon_protect_16, this.btnProtectDoc_Click);

            this.glyPassword = this.MakeGallery("glyPassword", "文档加密", "设置与清除文档密码", global::公文排版.Properties.Resources.icon_encrypt_16, false);
            this.glyPassword.Description = "设置与清除文档密码";
            this.glyPassword.ShowItemImage = false;
            this.glyPassword.ItemImageSize = new Size(16, 16);
            this.btnSetPW = this.MakeButton("btnSetPW", "设置密码", "设置文档打开密码", global::公文排版.Properties.Resources.icon_encrypt_16, this.btnSetPW_Click);
            this.glyPassword.Buttons.Add(this.btnSetPW);
            this.btnClearOpenPW = this.MakeButton("btnClearOpenPW", "清除打开密码", "清除文档打开密码", global::公文排版.Properties.Resources.icon_encrypt_16, this.btnClaerPW_Click);
            this.glyPassword.Buttons.Add(this.btnClearOpenPW);
            this.btnClearProtectPW = this.MakeButton("btnClearProtectPW", "清除修改密码", "清除文档修改密码", global::公文排版.Properties.Resources.icon_encrypt_16, this.btnClearProtectPW_Click);
            this.glyPassword.Buttons.Add(this.btnClearProtectPW);

            this.group6.Items.Add(this.glyBak);
            this.group6.Items.Add(this.btnBatchPdf);
            this.group6.Items.Add(this.btnBatchMerge);
            this.group6.Items.Add(this.mnuBatchSplit);
            this.group6.Items.Add(this.mnuQuickPrint);
            this.group6.Items.Add(this.btnProtectDoc);
            this.group6.Items.Add(this.glyPassword);
            this.group6.Label = "发布导出";
            this.group6.Name = "group6";
            dlGroup6.ScreenTip = "修改文档摘要信息";
            this.group6.DialogLauncher = dlGroup6;
            this.group6.DialogLauncherClick += this.group6_DialogLauncherClick;

            // ==================== 组 7：其他 ====================
            this.group5 = this.Factory.CreateRibbonGroup();

            this.btnGlobalConfig = this.MakeLargeButton("btnGlobalConfig", "全局配置", "打开全局配置与高级功能", global::公文排版.Properties.Resources.icon_settings_32, this.btnAbout_Click);

            this.mnuPreset = this.MakeMenu("mnuPreset", "方案切换", "切换排版方案与导入导出配置", global::公文排版.Properties.Resources.icon_preset_16);
            this.btnPresetAgency = this.MakeButton("btnPresetAgency", "机关实务版", "切换至机关公文排版实务版方案", global::公文排版.Properties.Resources.icon_preset_16, this.BtnPresetAgency_Click);
            this.mnuPreset.Items.Add(this.btnPresetAgency);
            this.btnPresetStrict = this.MakeButton("btnPresetStrict", "GB/T 9704 严格版", "切换至 GB/T 9704 严格版方案", global::公文排版.Properties.Resources.icon_preset_16, this.BtnPresetStrict_Click);
            this.mnuPreset.Items.Add(this.btnPresetStrict);
            this.mnuPreset.Items.Add(this.MakeSep());
            this.btnToggleNumberMode = this.MakeButton("btnToggleNumberMode", "序号模式切换", "切换标题序号模式", global::公文排版.Properties.Resources.icon_renumber_16, this.BtnToggleNumberMode_Click);
            this.mnuPreset.Items.Add(this.btnToggleNumberMode);
            this.mnuPreset.Items.Add(this.MakeSep());
            this.btnExportConfig = this.MakeButton("btnExportConfig", "导出配置", "将当前配置导出为 JSON 文件", global::公文排版.Properties.Resources.icon_export_32, this.btnExportConfig_Click);
            this.mnuPreset.Items.Add(this.btnExportConfig);
            this.btnImportConfig = this.MakeButton("btnImportConfig", "导入配置", "从 JSON 文件导入并合并配置", global::公文排版.Properties.Resources.icon_open_folder_16, this.btnImportConfig_Click);
            this.mnuPreset.Items.Add(this.btnImportConfig);
            this.btnOpenConfigDir = this.MakeButton("btnOpenConfigDir", "打开配置目录", "在资源管理器中打开配置文件所在目录", global::公文排版.Properties.Resources.icon_open_folder_16, this.btnOpenConfigDir_Click);
            this.mnuPreset.Items.Add(this.btnOpenConfigDir);

            this.btnTemplateRepo = this.MakeButton("btnTemplateRepo", "模板仓库", "便携公文模板仓库：绑定目录、基于模板新建公文、存为模板", global::公文排版.Properties.Resources.icon_template_repo_16, this.btnTemplateRepo_Click);

            this.mnuScriptAbout = this.MakeMenu("mnuScriptAbout", "脚本关于", "脚本、朗读与关于", global::公文排版.Properties.Resources.icon_script_about_16);
            this.btnVBA = this.MakeButton("btnVBA", "运行VBA脚本", "运行VBA脚本", global::公文排版.Properties.Resources.icon_script_about_16, this.btnVBA_Click);
            this.mnuScriptAbout.Items.Add(this.btnVBA);
            this.btnClearVBA = this.MakeButton("btnClearVBA", "代码清理", "快速清理文档中的VBA代码", global::公文排版.Properties.Resources.icon_cleanup_16, this.btnClearVBA_Click);
            this.mnuScriptAbout.Items.Add(this.btnClearVBA);
            this.mnuScriptAbout.Items.Add(this.MakeSep());
            this.mnuVBA = this.MakeMenu("mnuVBA", "预设脚本", "预设VBA脚本", global::公文排版.Properties.Resources.icon_script_about_16);
            this.mnuVBA.Dynamic = true;
            this.mnuScriptAbout.Items.Add(this.mnuVBA);
            this.mnuScript = this.MakeMenu("mnuScript", "历史脚本", "最近使用的VBA脚本", global::公文排版.Properties.Resources.icon_script_about_16);
            this.mnuScript.Dynamic = true;
            this.mnuScriptAbout.Items.Add(this.mnuScript);
            this.mnuScriptAbout.Items.Add(this.MakeSep());
            this.btnSpeak = this.MakeToggle("btnSpeak", "朗读", "选中文字或全文进行朗读", global::公文排版.Properties.Resources.icon_speak_16, this.btnSpeak_Click);
            this.mnuScriptAbout.Items.Add(this.btnSpeak);
            this.btnSpeakOption = this.MakeButton("btnSpeakOption", "朗读设置", "设置朗读语速、音量和音色", global::公文排版.Properties.Resources.icon_speak_16, this.BtnSpeakOption_Click);
            this.mnuScriptAbout.Items.Add(this.btnSpeakOption);
            this.mnuScriptAbout.Items.Add(this.MakeSep());
            this.btnOpenDocFolder = this.MakeButton("btnOpenDocFolder", "打开文档目录", "在资源管理器中打开当前文档所在目录", global::公文排版.Properties.Resources.icon_open_folder_16, this.btnOpenDocFolder_Click);
            this.mnuScriptAbout.Items.Add(this.btnOpenDocFolder);
            this.mnuScriptAbout.Items.Add(this.MakeSep());
            this.btnAbout = this.MakeButton("btnAbout", "关于插件", "关于小恐龙公文排版助手", global::公文排版.Properties.Resources.icon_script_about_16, this.btnAbout_Click);
            this.mnuScriptAbout.Items.Add(this.btnAbout);
            this.btnHelp = this.MakeButton("btnHelp", "在线帮助", "访问在线帮助", global::公文排版.Properties.Resources.icon_script_about_16, this.btnHelp_Click);
            this.mnuScriptAbout.Items.Add(this.btnHelp);
            this.btnXkonglong = this.MakeButton("btnXkonglong", "访问网站", "访问小恐龙官网", global::公文排版.Properties.Resources.icon_script_about_16, this.btnXkonglong_Click);
            this.mnuScriptAbout.Items.Add(this.btnXkonglong);
            this.btnEmail = this.MakeButton("btnEmail", "建议反馈", "发送邮件反馈建议", global::公文排版.Properties.Resources.icon_script_about_16, this.btnEmail_Click);
            this.mnuScriptAbout.Items.Add(this.btnEmail);

            this.group5.Items.Add(this.btnGlobalConfig);
            this.group5.Items.Add(this.mnuPreset);
            this.group5.Items.Add(this.btnTemplateRepo);
            this.group5.Items.Add(this.mnuScriptAbout);
            this.group5.Label = "其他";
            this.group5.Name = "group5";
            dlGroup5.ScreenTip = "列出所有快捷键";
            this.group5.DialogLauncher = dlGroup5;
            this.group5.DialogLauncherClick += this.group5_DialogLauncherClick;

            // ==================== 选项卡与全局事件 ====================
            this.tabXKl.Groups.Add(this.group1);
            this.tabXKl.Groups.Add(this.group3);
            this.tabXKl.Groups.Add(this.group4);
            this.tabXKl.Groups.Add(this.grpTableImage);
            this.tabXKl.Groups.Add(this.grpReview);
            this.tabXKl.Groups.Add(this.group6);
            this.tabXKl.Groups.Add(this.group5);
            this.tabXKl.KeyTip = "XKL";
            this.tabXKl.Label = "公文";
            this.tabXKl.Name = "tabXKl";

            this.Name = "Ribbon1";
            this.RibbonType = "Microsoft.Word.Document";
            this.Tabs.Add(this.tabXKl);
            this.Close += new System.EventHandler(this.Ribbon1_Close);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.Ribbon1_Load);
        }

        #endregion

        private RibbonButton MakeButton(string name, string label, string screenTip, Bitmap image, RibbonControlEventHandler click)
        {
            RibbonButton button = this.Factory.CreateRibbonButton();
            button.Name = name;
            button.Label = label;
            button.ScreenTip = screenTip;
            button.Image = image;
            button.ShowImage = true;
            if (click != null)
            {
                button.Click += click;
            }
            return button;
        }

        private RibbonButton MakeLargeButton(string name, string label, string screenTip, Bitmap image, RibbonControlEventHandler click)
        {
            RibbonButton button = MakeButton(name, label, screenTip, image, click);
            button.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            return button;
        }

        private RibbonToggleButton MakeToggle(string name, string label, string screenTip, Bitmap image, RibbonControlEventHandler click)
        {
            RibbonToggleButton button = this.Factory.CreateRibbonToggleButton();
            button.Name = name;
            button.Label = label;
            button.ScreenTip = screenTip;
            button.Image = image;
            button.ShowImage = true;
            if (click != null)
            {
                button.Click += click;
            }
            return button;
        }

        private RibbonMenu MakeMenu(string name, string label, string screenTip, Bitmap image)
        {
            RibbonMenu menu = this.Factory.CreateRibbonMenu();
            menu.Name = name;
            menu.Label = label;
            menu.ScreenTip = screenTip;
            menu.Image = image;
            menu.ShowImage = true;
            return menu;
        }

        private RibbonGallery MakeGallery(string name, string label, string screenTip, Bitmap image, bool large)
        {
            RibbonGallery gallery = this.Factory.CreateRibbonGallery();
            gallery.Name = name;
            gallery.Label = label;
            gallery.ScreenTip = screenTip;
            gallery.Image = image;
            gallery.ShowImage = true;
            if (large)
            {
                gallery.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            }
            return gallery;
        }

        private RibbonSeparator MakeSep()
        {
            return this.Factory.CreateRibbonSeparator();
        }

        private void AddSymbolItems()
        {
            string[] labels = new string[]
            {
                "㎡", "m³", "‰", "℃", "·", "……", "——", "～",
                "〔〕", "《》", "〈〉", "×", "÷",
                "①", "②", "③", "④", "⑤", "⑥", "⑦", "⑧", "⑨", "⑩",
                "□", "★", "※", "￥", "√", "⚪", "☑", "☒", "☐"
            };
            for (int i = 0; i < labels.Length; i++)
            {
                RibbonDropDownItem item = this.Factory.CreateRibbonDropDownItem();
                item.Label = labels[i];
                item.ScreenTip = "插入符号 " + labels[i];
                this.glySymbol.Items.Add(item);
            }
        }

        private void AddExportItems()
        {
            string[] labels = new string[] { "导出为PDF", "导出为DOC", "导出为PNG", "导出为JPG" };
            for (int i = 0; i < labels.Length; i++)
            {
                RibbonDropDownItem item = this.Factory.CreateRibbonDropDownItem();
                item.Label = labels[i];
                item.ScreenTip = labels[i];
                item.Image = global::公文排版.Properties.Resources.icon_export_32;
                this.glyBak.Items.Add(item);
            }
        }

        internal RibbonTab tabXKl;

        internal RibbonGroup group1;
        internal RibbonGroup group3;
        internal RibbonGroup group4;
        internal RibbonGroup grpTableImage;
        internal RibbonGroup grpReview;
        internal RibbonGroup group6;
        internal RibbonGroup group5;

        internal RibbonMenu mnuAutoFormat;
        internal RibbonButton btnAutoFormatPlan;
        internal RibbonButton btnTitleSmartWrap;
        internal RibbonMenu mnuPageMargin;
        internal RibbonToggleButton btnPaper;
        internal RibbonButton btnInsertPaper;
        internal RibbonButton btnMarginOfficial;
        internal RibbonButton btnMarginLetter;
        internal RibbonButton btnMarginDefault;
        internal RibbonButton btnPageOrientation;
        internal RibbonButton btnInsertPortraitPage;
        internal RibbonButton btnBindLine;
        internal RibbonButton btnRemoveBindLine;
        internal RibbonMenu mnuIndent;
        internal RibbonButton btnInsert2;
        internal RibbonButton btnLeft;
        internal RibbonButton btnIndentLeft1;
        internal RibbonButton btnIndentLeft2;
        internal RibbonButton btnIndentRight1;
        internal RibbonButton btnIndentRight2;
        internal RibbonButton btnIndentRight4;
        internal RibbonButton btnParagraphDialog;
        internal RibbonMenu mnuLineSpacing;
        internal RibbonButton btnSpacingFixed28;
        internal RibbonButton btnSpacingFixed2895;
        internal RibbonButton btnSpacingFixed12;
        internal RibbonButton btnSpacingSingle;
        internal RibbonButton btnSpacing12;
        internal RibbonButton btnSpacing15;
        internal RibbonButton btnSpacing2;
        internal RibbonButton btnSpacing25;

        internal RibbonButton btnNormal;
        internal RibbonButton btnTitleHei;
        internal RibbonButton btnSubTitle;
        internal RibbonButton btnInlineHeading;
        internal RibbonMenu mnuTitle1;
        internal RibbonMenu mnuTitle2;
        internal RibbonMenu mnuTitle3;
        internal RibbonMenu mnuTitle4;
        internal RibbonButton btnRenumber;
        internal RibbonMenu mnuStyle;
        internal RibbonButton btnTitleSmartWrapStyle;
        internal RibbonButton btnStyle;
        internal RibbonButton btnStyleR;
        internal RibbonButton btnHead;
        internal RibbonButton btnName;
        internal RibbonButton btnFoot;
        internal RibbonButton btnNum2Txt;
        internal RibbonButton btnClearFormat;

        internal RibbonMenu mnuRedHeader;
        internal RibbonButton btnHeadSingle;
        internal RibbonButton btnHeadMulti;
        internal RibbonButton btnRedHeaderWizard;
        internal RibbonMenu mnuRedLine;
        internal RibbonButton btnLine1;
        internal RibbonButton btnLineH1;
        internal RibbonButton btnLineH2;
        internal RibbonButton btnRedLineStar;
        internal RibbonButton btnRedLineParty;
        internal RibbonButton btnRedLineEqual;
        internal RibbonButton btnRedLineTopBottom;
        internal RibbonButton btnRedLineBottomTop;
        internal RibbonButton btnRedLineClear;
        internal RibbonMenu mnuBanjiClosing;
        internal RibbonButton btnFootSingle;
        internal RibbonButton btnFootDouble;
        internal RibbonButton btnDate;
        internal RibbonButton btnBanjiWizard;
        internal RibbonButton btnClosingAlign;
        internal RibbonButton btnDateChinese;
        internal RibbonGallery glyFoot;
        internal RibbonButton btnNumberCenter;
        internal RibbonButton btnNumberRight;
        internal RibbonButton btnNumberOutside;
        internal RibbonButton btnNumberOnLocation;
        internal RibbonButton btnNumberSkipCover;
        internal RibbonButton btnNumberLandscape;
        internal RibbonGallery glySymbol;
        internal RibbonButton btnSymbol_zkh;
        internal RibbonButton btnSymbol_hkh;
        internal RibbonButton btnSymbol_index;
        internal RibbonButton btnAttachmentNote;
        internal RibbonMenu mnuSeal;
        internal RibbonButton btnInsertSignPicLink;
        internal RibbonButton btnInsertSignPicSave;
        internal RibbonButton btnSealManager;
        internal RibbonButton btnSealQuick;

        internal RibbonMenu mnuTableFormat;
        internal RibbonButton btnTableGrid;
        internal RibbonButton btnTableThreeLine;
        internal RibbonButton btnTableRepeatHeader;
        internal RibbonButton btnTableFitMargin;
        internal RibbonMenu mnuImageTools;
        internal RibbonButton btnImageCenter;
        internal RibbonMenu mnuSelect;
        internal RibbonButton btnSelectSharp;
        internal RibbonButton btnSelectTables;
        internal RibbonButton btnSelectCurrentPage;
        internal RibbonButton btnSelectObject;
        internal RibbonMenu mnuConvert;
        internal RibbonMenu mnuInLineSharp;
        internal RibbonButton btnSharp2OnText;
        internal RibbonButton btnSharp2Wrapping;
        internal RibbonButton btnSharp2TopBonttom;
        internal RibbonButton btnSharp2Top;

        internal RibbonButton btnAuditPane;
        internal RibbonMenu mnuCleanFinal;
        internal RibbonButton btnCleanFinalPlan;
        internal RibbonButton btnDesensitize;
        internal RibbonMenu mnuCharMarks;
        internal RibbonToggleButton btnUnderDot;
        internal RibbonToggleButton btnHideFont;
        internal RibbonMenu mnuFontChange;
        internal RibbonButton btnFontFSgb2312;
        internal RibbonButton btnFontFS;
        internal RibbonButton btnFontFZFS2FS;
        internal RibbonButton btnFontFS2FZFS;
        internal RibbonButton btnFontKTgb2312;
        internal RibbonButton btnFontKT;
        internal RibbonButton btnFontFZKT2KT;
        internal RibbonButton btnFontKT2FZKT;
        internal RibbonButton btnFontBS2HT;
        internal RibbonButton btnFontHT2BS;
        internal RibbonButton btnFontChangeDialog;
        internal RibbonButton btnFontCheck;
        internal RibbonMenu mnuCleanup;
        internal RibbonButton btnFormatFullLine;
        internal RibbonButton btnFormatR2N;
        internal RibbonButton btnFormatDelSpace;
        internal RibbonButton btnFormatDelSelectSpace;
        internal RibbonButton btnFormatDelEmptyLine;
        internal RibbonButton btnFormatDelSelectEmptyLine;
        internal RibbonButton btnFormatDelGraphic;
        internal RibbonButton btnFormatRemoveURL;
        internal RibbonButton btnFormatAddSpace;
        internal RibbonButton btnFormatE2C;
        internal RibbonButton btnFormatC2E;
        internal RibbonButton btnFormatFrame2txt;
        internal RibbonButton btnFormatParaPage;
        internal RibbonButton btnHeadNoLine;
        internal RibbonButton btnHeadDelete;
        internal RibbonButton btnCleanupPageBreak;
        internal RibbonButton btnCleanupSectionBreak;
        internal RibbonButton btnCleanupFooter;
        internal RibbonButton btnCleanupImages;
        internal RibbonButton btnCleanupTables;
        internal RibbonButton btnCleanupCharts;
        internal RibbonButton btnCleanupTextFrames;

        internal RibbonGallery glyBak;
        internal RibbonButton btnSaveAsPDF;
        internal RibbonButton btnSaveAsDoc;
        internal RibbonButton btnSaveAsPic;
        internal RibbonButton btnSaveAsJPG;
        internal RibbonButton btnSaveAsPicAt;
        internal RibbonButton btnBatchPdf;
        internal RibbonButton btnBatchMerge;
        internal RibbonMenu mnuBatchSplit;
        internal RibbonButton btnSplitBySection;
        internal RibbonButton btnSplitByPage;
        internal RibbonButton btnSplitSelection;
        internal RibbonButton btnBatchToolbox;
        internal RibbonMenu mnuQuickPrint;
        internal RibbonButton btnPrintDirect;
        internal RibbonButton btnPrintCurrentPage;
        internal RibbonButton btnPrintOdd;
        internal RibbonButton btnPrintEven;
        internal RibbonToggleButton btnProtectDoc;
        internal RibbonGallery glyPassword;
        internal RibbonButton btnSetPW;
        internal RibbonButton btnClearOpenPW;
        internal RibbonButton btnClearProtectPW;

        internal RibbonButton btnGlobalConfig;
        internal RibbonMenu mnuPreset;
        internal RibbonButton btnPresetAgency;
        internal RibbonButton btnPresetStrict;
        internal RibbonButton btnToggleNumberMode;
        internal RibbonButton btnExportConfig;
        internal RibbonButton btnImportConfig;
        internal RibbonButton btnOpenConfigDir;
        internal RibbonButton btnTemplateRepo;
        internal RibbonMenu mnuScriptAbout;
        internal RibbonButton btnVBA;
        internal RibbonButton btnClearVBA;
        internal RibbonMenu mnuVBA;
        internal RibbonMenu mnuScript;
        internal RibbonToggleButton btnSpeak;
        internal RibbonButton btnSpeakOption;
        internal RibbonButton btnOpenDocFolder;
        internal RibbonButton btnAbout;
        internal RibbonButton btnHelp;
        internal RibbonButton btnXkonglong;
        internal RibbonButton btnEmail;
    }

    partial class ThisRibbonCollection
    {
        internal Ribbon1 Ribbon1
        {
            get { return this.GetRibbon<Ribbon1>(); }
        }
    }
}
