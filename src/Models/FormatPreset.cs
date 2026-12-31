using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.Serialization;

namespace 公文排版.Models
{
    public enum TitleNumberingMode
    {
        PlainText = 0,
        WordList = 1
    }

    [DataContract]
    public class FontSpec
    {
        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public float SizePt { get; set; }

        [DataMember]
        public bool Bold { get; set; }

        [DataMember]
        public bool Italic { get; set; }

        public FontSpec()
        {
            Name = "仿宋";
            SizePt = 16f;
        }

        public FontSpec(string name, float sizePt, bool bold = false, bool italic = false)
        {
            Name = name;
            SizePt = sizePt;
            Bold = bold;
            Italic = italic;
        }

        public FontSpec Clone()
        {
            return new FontSpec(Name, SizePt, Bold, Italic);
        }

        public Font ToDrawingFont()
        {
            FontStyle style = FontStyle.Regular;
            if (Bold) style |= FontStyle.Bold;
            if (Italic) style |= FontStyle.Italic;
            float size = SizePt > 0 ? SizePt : 16f;
            string safeName = string.IsNullOrEmpty(Name) ? "仿宋" : Name;
            try
            {
                return new Font(safeName, size, style, GraphicsUnit.Point);
            }
            catch
            {
                return new Font("宋体", size, style, GraphicsUnit.Point);
            }
        }

        public static FontSpec FromDrawingFont(Font font)
        {
            if (font == null) return new FontSpec();
            return new FontSpec(font.Name, font.SizeInPoints, font.Bold, font.Italic);
        }
    }

    [DataContract]
    public class FormatPreset
    {
        public const string AgencyPracticeId = "agency-practice";
        public const string Gb9704StrictId = "gb9704-strict";
        public const string CustomId = "custom";

        [DataMember]
        public string Id { get; set; }

        [DataMember]
        public string DisplayName { get; set; }

        [DataMember]
        public float TopMarginMm { get; set; }

        [DataMember]
        public float BottomMarginMm { get; set; }

        [DataMember]
        public float LeftMarginMm { get; set; }

        [DataMember]
        public float RightMarginMm { get; set; }

        [DataMember]
        public float FooterDistanceMm { get; set; }

        [DataMember]
        public int LinesPerPage { get; set; }

        [DataMember]
        public int CharsPerLine { get; set; }

        [DataMember]
        public bool UseGridLayout { get; set; }

        [DataMember]
        public bool UseFixedLineSpacing { get; set; }

        [DataMember]
        public float LineSpacingPt { get; set; }

        [DataMember]
        public float FirstLineIndentChars { get; set; }

        [DataMember]
        public float TitleIndentChars { get; set; }

        [DataMember]
        public bool JustifyBodyText { get; set; }

        [DataMember]
        public int NumberingModeValue { get; set; }

        public TitleNumberingMode NumberingMode
        {
            get
            {
                return NumberingModeValue == (int)TitleNumberingMode.WordList
                    ? TitleNumberingMode.WordList
                    : TitleNumberingMode.PlainText;
            }
            set
            {
                NumberingModeValue = (int)value;
            }
        }

        [DataMember]
        public string LatinFontName { get; set; }

        [DataMember]
        public string NumberFontName { get; set; }

        [DataMember]
        public FontSpec DocTitle { get; set; }

        [DataMember]
        public FontSpec SubTitle { get; set; }

        [DataMember]
        public FontSpec Heading1 { get; set; }

        [DataMember]
        public FontSpec Heading2 { get; set; }

        [DataMember]
        public FontSpec Heading3 { get; set; }

        [DataMember]
        public FontSpec Heading4 { get; set; }

        [DataMember]
        public FontSpec BodyText { get; set; }

        [DataMember]
        public FontSpec HeaderElement { get; set; }

        [DataMember]
        public FontSpec SignerName { get; set; }

        [DataMember]
        public FontSpec BanjiText { get; set; }

        [DataMember]
        public FontSpec PageNumber { get; set; }

        public FormatPreset Clone(string newId = null, string newDisplayName = null)
        {
            return new FormatPreset
            {
                Id = newId ?? Id,
                DisplayName = newDisplayName ?? DisplayName,
                TopMarginMm = TopMarginMm,
                BottomMarginMm = BottomMarginMm,
                LeftMarginMm = LeftMarginMm,
                RightMarginMm = RightMarginMm,
                FooterDistanceMm = FooterDistanceMm,
                LinesPerPage = LinesPerPage,
                CharsPerLine = CharsPerLine,
                UseGridLayout = UseGridLayout,
                UseFixedLineSpacing = UseFixedLineSpacing,
                LineSpacingPt = LineSpacingPt,
                FirstLineIndentChars = FirstLineIndentChars,
                TitleIndentChars = TitleIndentChars,
                JustifyBodyText = JustifyBodyText,
                NumberingModeValue = NumberingModeValue,
                LatinFontName = LatinFontName,
                NumberFontName = NumberFontName,
                DocTitle = DocTitle != null ? DocTitle.Clone() : new FontSpec("方正小标宋简体", 22f),
                SubTitle = SubTitle != null ? SubTitle.Clone() : new FontSpec("楷体", 16f, false, false),
                Heading1 = Heading1 != null ? Heading1.Clone() : new FontSpec("黑体", 16f),
                Heading2 = Heading2 != null ? Heading2.Clone() : new FontSpec("楷体", 16f, true),
                Heading3 = Heading3 != null ? Heading3.Clone() : new FontSpec("仿宋", 16f, true),
                Heading4 = Heading4 != null ? Heading4.Clone() : new FontSpec("仿宋", 16f),
                BodyText = BodyText != null ? BodyText.Clone() : new FontSpec("仿宋", 16f),
                HeaderElement = HeaderElement != null ? HeaderElement.Clone() : new FontSpec("黑体", 16f),
                SignerName = SignerName != null ? SignerName.Clone() : new FontSpec("楷体", 16f),
                BanjiText = BanjiText != null ? BanjiText.Clone() : new FontSpec("仿宋", 14f),
                PageNumber = PageNumber != null ? PageNumber.Clone() : new FontSpec("宋体", 14f)
            };
        }

        public void EnsureDefaults()
        {
            if (TopMarginMm <= 0) TopMarginMm = 37f;
            if (BottomMarginMm <= 0) BottomMarginMm = 35f;
            if (LeftMarginMm <= 0) LeftMarginMm = 28f;
            if (RightMarginMm <= 0) RightMarginMm = 26f;
            if (FooterDistanceMm <= 0) FooterDistanceMm = 24.7f;
            if (LinesPerPage <= 0) LinesPerPage = 22;
            if (CharsPerLine <= 0) CharsPerLine = 28;
            if (LineSpacingPt <= 0) LineSpacingPt = 28f;
            if (FirstLineIndentChars < 0) FirstLineIndentChars = 2f;
            if (TitleIndentChars < 0) TitleIndentChars = 2f;
            if (string.IsNullOrWhiteSpace(LatinFontName)) LatinFontName = "Times New Roman";
            if (string.IsNullOrWhiteSpace(NumberFontName)) NumberFontName = "Times New Roman";
            if (DocTitle == null) DocTitle = new FontSpec("方正小标宋简体", 22f);
            if (SubTitle == null) SubTitle = new FontSpec("楷体", 16f, false, false);
            if (Heading1 == null) Heading1 = new FontSpec("黑体", 16f);
            if (Heading2 == null) Heading2 = new FontSpec("楷体", 16f, true);
            if (Heading3 == null) Heading3 = new FontSpec("仿宋", 16f, true);
            if (Heading4 == null) Heading4 = new FontSpec("仿宋", 16f);
            if (BodyText == null) BodyText = new FontSpec("仿宋", 16f);
            if (HeaderElement == null) HeaderElement = new FontSpec("黑体", 16f);
            if (SignerName == null) SignerName = new FontSpec("楷体", 16f);
            if (BanjiText == null) BanjiText = new FontSpec("仿宋", 14f);
            if (PageNumber == null) PageNumber = new FontSpec("宋体", 14f);
        }

        public static FormatPreset CreateAgencyPracticeDefault()
        {
            return new FormatPreset
            {
                Id = AgencyPracticeId,
                DisplayName = "机关实务版（默认）",
                TopMarginMm = 37f,
                BottomMarginMm = 35f,
                LeftMarginMm = 28f,
                RightMarginMm = 26f,
                FooterDistanceMm = 24.7f,
                LinesPerPage = 22,
                CharsPerLine = 28,
                UseGridLayout = true,
                UseFixedLineSpacing = true,
                LineSpacingPt = 28f,
                FirstLineIndentChars = 2f,
                TitleIndentChars = 2f,
                JustifyBodyText = true,
                NumberingMode = TitleNumberingMode.PlainText,
                LatinFontName = "Times New Roman",
                NumberFontName = "Times New Roman",
                DocTitle = new FontSpec("方正小标宋简体", 22f, false, false),
                SubTitle = new FontSpec("楷体", 16f, false, false),
                Heading1 = new FontSpec("黑体", 16f, false, false),
                Heading2 = new FontSpec("楷体", 16f, true, false),
                Heading3 = new FontSpec("仿宋", 16f, true, false),
                Heading4 = new FontSpec("仿宋", 16f, false, false),
                BodyText = new FontSpec("仿宋", 16f, false, false),
                HeaderElement = new FontSpec("黑体", 16f, false, false),
                SignerName = new FontSpec("楷体", 16f, false, false),
                BanjiText = new FontSpec("仿宋", 14f, false, false),
                PageNumber = new FontSpec("宋体", 14f, false, false)
            };
        }

        public static FormatPreset CreateGb9704StrictDefault()
        {
            FormatPreset preset = CreateAgencyPracticeDefault();
            preset.Id = Gb9704StrictId;
            preset.DisplayName = "GB/T 9704—2012 严格版";
            preset.Heading2.Bold = false;
            preset.Heading3.Bold = false;
            return preset;
        }

        public static FormatPreset CreateCustomDefault()
        {
            return CreateAgencyPracticeDefault().Clone(CustomId, "用户自定义");
        }
    }

    [DataContract]
    public class HelpUrlSet
    {
        public const string DefaultBaseUrl = "https://gw.xkonglong.com";

        [DataMember]
        public string OnlineHelp { get; set; }

        [DataMember]
        public string PaperSetupHelp { get; set; }

        [DataMember]
        public string AdvancedHelp { get; set; }

        public HelpUrlSet()
        {
            OnlineHelp = DefaultBaseUrl;
            PaperSetupHelp = DefaultBaseUrl;
            AdvancedHelp = DefaultBaseUrl;
        }

        public void EnsureDefaults()
        {
            if (string.IsNullOrWhiteSpace(OnlineHelp)) OnlineHelp = DefaultBaseUrl;
            if (string.IsNullOrWhiteSpace(PaperSetupHelp)) PaperSetupHelp = DefaultBaseUrl;
            if (string.IsNullOrWhiteSpace(AdvancedHelp)) AdvancedHelp = DefaultBaseUrl;
        }
    }

    [DataContract]
    public class AppPreferences
    {
        [DataMember]
        public float ExportDpi { get; set; }

        [DataMember]
        public string VbaFolder { get; set; }

        [DataMember]
        public List<string> VbaHistory { get; set; }

        [DataMember]
        public string TemplateRepoPath { get; set; }

        [DataMember]
        public bool DefaultPrintDuplexHint { get; set; }

        [DataMember]
        public HelpUrlSet HelpUrls { get; set; }

        public AppPreferences()
        {
            ExportDpi = 200f;
            VbaFolder = string.Empty;
            VbaHistory = new List<string>();
            TemplateRepoPath = string.Empty;
            DefaultPrintDuplexHint = true;
            HelpUrls = new HelpUrlSet();
        }

        public void EnsureDefaults()
        {
            if (ExportDpi <= 0) ExportDpi = 200f;
            if (VbaFolder == null) VbaFolder = string.Empty;
            if (VbaHistory == null) VbaHistory = new List<string>();
            if (TemplateRepoPath == null) TemplateRepoPath = string.Empty;
            if (HelpUrls == null) HelpUrls = new HelpUrlSet();
            HelpUrls.EnsureDefaults();
        }
    }

    [DataContract]
    public class UnitProfile
    {
        [DataMember]
        public string Id { get; set; }

        [DataMember]
        public string OrgName { get; set; }

        [DataMember]
        public string OrgNameLine2 { get; set; }

        [DataMember]
        public string DocCodePrefix { get; set; }

        [DataMember]
        public string DefaultSigner { get; set; }

        [DataMember]
        public string CcTargets { get; set; }

        [DataMember]
        public string PrintOrg { get; set; }

        [DataMember]
        public string RedLineStyle { get; set; }

        [DataMember]
        public string DefaultHeaderFont { get; set; }

        [DataMember]
        public float DefaultHeaderSizePt { get; set; }

        public UnitProfile()
        {
            Id = "default-unit";
            OrgName = "XX单位";
            OrgNameLine2 = string.Empty;
            DocCodePrefix = "XX发";
            DefaultSigner = string.Empty;
            CcTargets = string.Empty;
            PrintOrg = "XX单位办公室";
            RedLineStyle = "standard";
            DefaultHeaderFont = "方正小标宋简体";
            DefaultHeaderSizePt = 36f;
        }

        public static UnitProfile CreateDefault()
        {
            return new UnitProfile();
        }
    }

    [DataContract]
    public class SealProfile
    {
        [DataMember]
        public string Id { get; set; }

        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public string ImagePath { get; set; }

        [DataMember]
        public float WidthMm { get; set; }

        [DataMember]
        public bool IsProtected { get; set; }

        [DataMember]
        public string PasswordSalt { get; set; }

        [DataMember]
        public string PasswordHash { get; set; }

        public SealProfile()
        {
            Id = "default-seal";
            Name = "示例公章";
            ImagePath = string.Empty;
            WidthMm = 42f;
            IsProtected = false;
            PasswordSalt = string.Empty;
            PasswordHash = string.Empty;
        }

        public static SealProfile CreateDefault()
        {
            return new SealProfile();
        }
    }

    [DataContract]
    public class UserPresetStore
    {
        public const int CurrentSchemaVersion = 2;

        [DataMember]
        public int SchemaVersion { get; set; }

        [DataMember]
        public string ActivePresetId { get; set; }

        [DataMember]
        public List<FormatPreset> Presets { get; set; }

        [DataMember]
        public AppPreferences AppPreferences { get; set; }

        [DataMember]
        public List<UnitProfile> UnitProfiles { get; set; }

        [DataMember]
        public List<SealProfile> SealProfiles { get; set; }

        public UserPresetStore()
        {
            SchemaVersion = CurrentSchemaVersion;
            ActivePresetId = FormatPreset.AgencyPracticeId;
            Presets = new List<FormatPreset>();
            AppPreferences = new AppPreferences();
            UnitProfiles = new List<UnitProfile>();
            SealProfiles = new List<SealProfile>();
        }
    }
}
