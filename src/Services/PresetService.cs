using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Xml;
using 公文排版.Models;

namespace 公文排版.Services
{
    public sealed class PresetService
    {
        private const string PortableFlagFileName = "portable.flag";
        private const string PresetFileName = "presets.json";
        private const string StandardFolderName = "KongLongGongWen";
        private const string LegacyDefaultOnlineHelp = "https://mubu.com/doc/1gzHLVBLQo";
        private const string LegacyDefaultPaperSetupHelp = "https://mubu.com/doc/1mxzDwtUco";
        private const string LegacyDefaultAdvancedHelp = "https://mubu.com/doc/1AWmGNUJ9o";

        private static readonly object SyncRoot = new object();
        private static PresetService _current;

        private readonly string _dllDirectory;
        private string _storePath;
        private UserPresetStore _store;

        public static PresetService Current
        {
            get
            {
                if (_current == null)
                {
                    lock (SyncRoot)
                    {
                        if (_current == null)
                        {
                            _current = new PresetService(null);
                        }
                    }
                }
                return _current;
            }
        }

        public PresetService(string storePath)
        {
            _dllDirectory = GetDllDirectory();
            InitializeLocation(storePath);
            bool newlyCreated = LoadStore(false);
            EnsureBuiltInPresets();
            MigrateLegacySettings(newlyCreated);
        }

        /// <summary>
        /// 解析插件 DLL 所在目录，用于便携模式探测与相对路径解析。
        /// </summary>
        private static string GetDllDirectory()
        {
            try
            {
                string codeBase = Assembly.GetExecutingAssembly().CodeBase;
                if (!string.IsNullOrEmpty(codeBase))
                {
                    Uri uri = new Uri(codeBase);
                    string fullPath = Uri.UnescapeDataString(uri.LocalPath);
                    string dir = Path.GetDirectoryName(fullPath);
                    if (!string.IsNullOrEmpty(dir)) return dir;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PresetService.GetDllDirectory failed: " + ex.Message);
            }
            return AppDomain.CurrentDomain.BaseDirectory;
        }

        /// <summary>
        /// 双层便携探测：仅在构造时执行一次，结果缓存在只读属性中，单次 Word 会话内不再重复探测。
        /// </summary>
        private void InitializeLocation(string explicitStorePath)
        {
            string portableFlagPath = Path.Combine(_dllDirectory, PortableFlagFileName);
            string portableStorePath = Path.Combine(_dllDirectory, PresetFileName);

            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            string standardRoot = Path.Combine(appData, StandardFolderName);
            string standardStorePath = Path.Combine(standardRoot, PresetFileName);

            IsPortableMode = false;
            HasDualConfigConflict = false;
            ReadOnlyPortableConfigPath = string.Empty;

            bool hasPortableMarker = File.Exists(portableFlagPath) || File.Exists(portableStorePath);
            bool portableWritable = hasPortableMarker && IsDirectoryWritable(_dllDirectory);

            if (portableWritable)
            {
                IsPortableMode = true;
                _storePath = portableStorePath;
                DataRootDirectory = Path.Combine(_dllDirectory, "UserData");
            }
            else
            {
                IsPortableMode = false;
                _storePath = standardStorePath;
                DataRootDirectory = standardRoot;

                bool initialCopyDone = false;
                if (File.Exists(portableStorePath) && !File.Exists(standardStorePath))
                {
                    // 首次将便携包放入只读目录：尝试复制为初始标准配置，避免静默丢失原便携预设
                    try
                    {
                        if (!Directory.Exists(standardRoot))
                        {
                            Directory.CreateDirectory(standardRoot);
                        }
                        File.Copy(portableStorePath, standardStorePath, false);
                        initialCopyDone = true;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("PresetService.InitializeLocation copy portable config failed: " + ex.Message);
                        HasDualConfigConflict = true;
                        ReadOnlyPortableConfigPath = portableStorePath;
                    }
                }

                if (!initialCopyDone && !HasDualConfigConflict &&
                    File.Exists(portableStorePath) && File.Exists(standardStorePath))
                {
                    HasDualConfigConflict = true;
                    ReadOnlyPortableConfigPath = portableStorePath;
                }
            }

            if (!string.IsNullOrWhiteSpace(explicitStorePath))
            {
                _storePath = explicitStorePath;
            }
        }

        /// <summary>
        /// 目录写权限探测：只要临时探测文件写入成功即判定可写，删除失败仅记录日志不降级。
        /// </summary>
        private static bool IsDirectoryWritable(string directory)
        {
            if (string.IsNullOrEmpty(directory) || !Directory.Exists(directory)) return false;

            string probePath = Path.Combine(directory, ".write_test_" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                using (FileStream fs = new FileStream(probePath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    fs.WriteByte(0);
                    fs.Flush();
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PresetService.IsDirectoryWritable write failed: " + ex.Message);
                return false;
            }

            try
            {
                File.Delete(probePath);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PresetService.IsDirectoryWritable delete failed: " + ex.Message);
            }
            return true;
        }

        public static string GetDefaultStorePath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(appData, StandardFolderName, PresetFileName);
        }

        public string StorePath
        {
            get { return _storePath; }
        }

        public bool IsPortableMode { get; private set; }

        public string DataRootDirectory { get; private set; }

        public bool HasDualConfigConflict { get; private set; }

        public string ReadOnlyPortableConfigPath { get; private set; }

        public string DllDirectory
        {
            get { return _dllDirectory; }
        }

        /// <summary>
        /// 清除双配置冲突标记（导入合并完成后调用）。
        /// </summary>
        public void ClearDualConfigConflict()
        {
            HasDualConfigConflict = false;
            ReadOnlyPortableConfigPath = string.Empty;
        }

        /// <summary>
        /// 将持久化的相对路径还原为绝对路径；便携模式下相对插件 DLL 目录解析，标准模式下相对数据根目录解析。
        /// </summary>
        public string ResolveUserPath(string storedPath)
        {
            if (string.IsNullOrWhiteSpace(storedPath)) return storedPath;
            try
            {
                if (Path.IsPathRooted(storedPath)) return storedPath;
                string baseDir = IsPortableMode ? _dllDirectory : DataRootDirectory;
                if (string.IsNullOrEmpty(baseDir)) return storedPath;
                return Path.GetFullPath(Path.Combine(baseDir, storedPath));
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PresetService.ResolveUserPath failed: " + ex.Message);
                return storedPath;
            }
        }

        /// <summary>
        /// 便携模式下位于插件目录内的路径转为相对路径存储，整目录搬家后仍可解析；其余情况保持原样。
        /// </summary>
        public string ToPortableRelativePath(string fullPath)
        {
            if (string.IsNullOrWhiteSpace(fullPath)) return fullPath;
            if (!IsPortableMode) return fullPath;
            try
            {
                string normalizedFull = Path.GetFullPath(fullPath);
                string normalizedRoot = Path.GetFullPath(_dllDirectory);
                if (!normalizedRoot.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal))
                {
                    normalizedRoot += Path.DirectorySeparatorChar;
                }
                if (normalizedFull.StartsWith(normalizedRoot, StringComparison.OrdinalIgnoreCase))
                {
                    return normalizedFull.Substring(normalizedRoot.Length);
                }
                return normalizedFull;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PresetService.ToPortableRelativePath failed: " + ex.Message);
                return fullPath;
            }
        }

        /// <summary>
        /// 将 WinForms FontDialog 返回的近似字号还原为标准中文字号，保留其它 .5pt 字号不被粗暴取整。
        /// </summary>
        public static float NormalizePointSize(float sizePt)
        {
            if (Math.Abs(sizePt - 21.75f) < 0.05f) return 22f;    // 二号
            if (Math.Abs(sizePt - 15.75f) < 0.05f) return 16f;    // 三号
            if (Math.Abs(sizePt - 14.25f) < 0.05f) return 14f;    // 四号
            if (Math.Abs(sizePt - 10.5f) < 0.05f) return 10.5f;   // 五号
            return (float)Math.Round(sizePt * 2f) / 2f;           // 保留 0.5pt 精度
        }

        public void Load()
        {
            lock (SyncRoot)
            {
                LoadStore(true);
                EnsureBuiltInPresets();
            }
        }

        private bool LoadStore(bool saveWhenCreated)
        {
            lock (SyncRoot)
            {
                bool newlyCreated = false;
                try
                {
                    if (File.Exists(_storePath))
                    {
                        byte[] bytes = File.ReadAllBytes(_storePath);
                        using (MemoryStream ms = new MemoryStream(bytes))
                        {
                            DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(UserPresetStore));
                            UserPresetStore loaded = serializer.ReadObject(ms) as UserPresetStore;
                            if (loaded != null)
                            {
                                _store = loaded;
                                return false;
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("PresetService.Load failed: " + ex.Message);
                    TryBackupCorruptStore();
                }

                _store = CreateDefaultStore();
                newlyCreated = true;
                if (saveWhenCreated)
                {
                    Save();
                }
                return newlyCreated;
            }
        }

        private void TryBackupCorruptStore()
        {
            try
            {
                if (!File.Exists(_storePath)) return;
                string backup = _storePath + ".corrupt.bak";
                if (File.Exists(backup)) File.Delete(backup);
                File.Move(_storePath, backup);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PresetService.TryBackupCorruptStore failed: " + ex.Message);
            }
        }

        private static UserPresetStore CreateDefaultStore()
        {
            UserPresetStore store = new UserPresetStore
            {
                SchemaVersion = UserPresetStore.CurrentSchemaVersion,
                ActivePresetId = FormatPreset.AgencyPracticeId,
                Presets = new List<FormatPreset>
                {
                    FormatPreset.CreateAgencyPracticeDefault(),
                    FormatPreset.CreateGb9704StrictDefault(),
                    FormatPreset.CreateCustomDefault()
                },
                AppPreferences = new AppPreferences(),
                UnitProfiles = new List<UnitProfile>
                {
                    UnitProfile.CreateDefault()
                },
                SealProfiles = new List<SealProfile>
                {
                    SealProfile.CreateDefault()
                }
            };
            return store;
        }

        private AppPreferences EnsureAppPreferences()
        {
            if (_store == null) _store = CreateDefaultStore();
            if (_store.AppPreferences == null) _store.AppPreferences = new AppPreferences();
            _store.AppPreferences.EnsureDefaults();
            return _store.AppPreferences;
        }

        private void EnsureBuiltInPresets()
        {
            if (_store == null) _store = CreateDefaultStore();
            if (_store.Presets == null)
            {
                _store.Presets = new List<FormatPreset>();
            }

            if (FindPreset(FormatPreset.AgencyPracticeId) == null)
            {
                _store.Presets.Insert(0, FormatPreset.CreateAgencyPracticeDefault());
            }
            if (FindPreset(FormatPreset.Gb9704StrictId) == null)
            {
                _store.Presets.Add(FormatPreset.CreateGb9704StrictDefault());
            }
            if (FindPreset(FormatPreset.CustomId) == null)
            {
                _store.Presets.Add(FormatPreset.CreateCustomDefault());
            }

            for (int i = 0; i < _store.Presets.Count; i++)
            {
                if (_store.Presets[i] != null) _store.Presets[i].EnsureDefaults();
            }

            if (string.IsNullOrWhiteSpace(_store.ActivePresetId) || FindPreset(_store.ActivePresetId) == null)
            {
                _store.ActivePresetId = FormatPreset.AgencyPracticeId;
            }

            EnsureAppPreferences();

            if (_store.UnitProfiles == null)
            {
                _store.UnitProfiles = new List<UnitProfile>();
            }
            if (_store.UnitProfiles.Count == 0)
            {
                _store.UnitProfiles.Add(UnitProfile.CreateDefault());
            }

            if (_store.SealProfiles == null)
            {
                _store.SealProfiles = new List<SealProfile>();
            }
            if (_store.SealProfiles.Count == 0)
            {
                _store.SealProfiles.Add(SealProfile.CreateDefault());
            }
        }

        /// <summary>
        /// 单次静默迁移：仅在配置新建或 SchemaVersion 低于 v2 时执行，只读旧 Properties.Settings 中的遗留值。
        /// </summary>
        private void MigrateLegacySettings(bool newlyCreated)
        {
            bool needsMigration = newlyCreated || _store.SchemaVersion < UserPresetStore.CurrentSchemaVersion;
            if (!needsMigration)
            {
                EnsureAppPreferences();
                return;
            }

            try
            {
                AppPreferences prefs = EnsureAppPreferences();

                try
                {
                    StringCollection legacyHistory = Properties.Settings.Default.VBA历史;
                    if (legacyHistory != null)
                    {
                        for (int i = 0; i < legacyHistory.Count; i++)
                        {
                            string item = legacyHistory[i];
                            if (!string.IsNullOrWhiteSpace(item) && !prefs.VbaHistory.Contains(item))
                            {
                                prefs.VbaHistory.Add(item);
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("PresetService.MigrateLegacySettings VBA历史 failed: " + ex.Message);
                }

                try
                {
                    string legacyVbaFolder = Properties.Settings.Default.VBA路径;
                    if (!string.IsNullOrWhiteSpace(legacyVbaFolder) && string.IsNullOrWhiteSpace(prefs.VbaFolder))
                    {
                        prefs.VbaFolder = legacyVbaFolder;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("PresetService.MigrateLegacySettings VBA路径 failed: " + ex.Message);
                }

                try
                {
                    float legacyDpi = Properties.Settings.Default.DPI;
                    if (legacyDpi > 0f)
                    {
                        prefs.ExportDpi = legacyDpi;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("PresetService.MigrateLegacySettings DPI failed: " + ex.Message);
                }

                try
                {
                    string legacyOnlineHelp = Properties.Settings.Default.在线帮助;
                    if (!string.IsNullOrWhiteSpace(legacyOnlineHelp) &&
                        !string.Equals(legacyOnlineHelp, LegacyDefaultOnlineHelp, StringComparison.OrdinalIgnoreCase))
                    {
                        prefs.HelpUrls.OnlineHelp = legacyOnlineHelp;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("PresetService.MigrateLegacySettings 在线帮助 failed: " + ex.Message);
                }

                try
                {
                    string legacyPaperSetupHelp = Properties.Settings.Default.帮助_页面设置;
                    if (!string.IsNullOrWhiteSpace(legacyPaperSetupHelp) &&
                        !string.Equals(legacyPaperSetupHelp, LegacyDefaultPaperSetupHelp, StringComparison.OrdinalIgnoreCase))
                    {
                        prefs.HelpUrls.PaperSetupHelp = legacyPaperSetupHelp;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("PresetService.MigrateLegacySettings 帮助_页面设置 failed: " + ex.Message);
                }

                try
                {
                    string legacyAdvancedHelp = Properties.Settings.Default.帮助_高级功能;
                    if (!string.IsNullOrWhiteSpace(legacyAdvancedHelp) &&
                        !string.Equals(legacyAdvancedHelp, LegacyDefaultAdvancedHelp, StringComparison.OrdinalIgnoreCase))
                    {
                        prefs.HelpUrls.AdvancedHelp = legacyAdvancedHelp;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("PresetService.MigrateLegacySettings 帮助_高级功能 failed: " + ex.Message);
                }

                _store.SchemaVersion = UserPresetStore.CurrentSchemaVersion;
                Save();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PresetService.MigrateLegacySettings failed: " + ex.Message);
                _store.SchemaVersion = UserPresetStore.CurrentSchemaVersion;
            }
        }

        private FormatPreset FindPreset(string presetId)
        {
            if (_store == null || _store.Presets == null) return null;
            for (int i = 0; i < _store.Presets.Count; i++)
            {
                if (_store.Presets[i] != null &&
                    string.Equals(_store.Presets[i].Id, presetId, StringComparison.OrdinalIgnoreCase))
                {
                    return _store.Presets[i];
                }
            }
            return null;
        }

        public FormatPreset GetActivePreset()
        {
            lock (SyncRoot)
            {
                EnsureBuiltInPresets();
                return FindPreset(_store.ActivePresetId) ?? _store.Presets[0];
            }
        }

        public IList<FormatPreset> GetAllPresets()
        {
            lock (SyncRoot)
            {
                EnsureBuiltInPresets();
                return new List<FormatPreset>(_store.Presets);
            }
        }

        public AppPreferences GetAppPreferences()
        {
            lock (SyncRoot)
            {
                return EnsureAppPreferences();
            }
        }

        public UserPresetStore GetStore()
        {
            lock (SyncRoot)
            {
                EnsureBuiltInPresets();
                return _store;
            }
        }

        public void ExportToFile(string targetPath)
        {
            if (string.IsNullOrWhiteSpace(targetPath))
            {
                throw new ArgumentException("导出路径不能为空。", "targetPath");
            }

            lock (SyncRoot)
            {
                EnsureBuiltInPresets();
                _store.SchemaVersion = UserPresetStore.CurrentSchemaVersion;

                string dir = Path.GetDirectoryName(targetPath);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                using (FileStream fs = new FileStream(targetPath, FileMode.Create, FileAccess.Write, FileShare.None))
                using (XmlDictionaryWriter writer = JsonReaderWriterFactory.CreateJsonWriter(fs, Encoding.UTF8, true, true, "  "))
                {
                    DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(UserPresetStore));
                    serializer.WriteObject(writer, _store);
                    writer.Flush();
                }
            }
        }

        public void ImportFromFile(string sourcePath)
        {
            if (string.IsNullOrWhiteSpace(sourcePath))
            {
                throw new ArgumentException("导入路径不能为空。", "sourcePath");
            }
            if (!File.Exists(sourcePath))
            {
                throw new FileNotFoundException("未找到要导入的配置文件。", sourcePath);
            }

            byte[] bytes = File.ReadAllBytes(sourcePath);
            UserPresetStore imported;
            using (MemoryStream ms = new MemoryStream(bytes))
            {
                DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(UserPresetStore));
                imported = serializer.ReadObject(ms) as UserPresetStore;
            }

            if (imported == null)
            {
                throw new InvalidDataException("配置文件内容不是有效的预设配置。");
            }

            lock (SyncRoot)
            {
                _store = imported;
                _store.SchemaVersion = UserPresetStore.CurrentSchemaVersion;
                EnsureBuiltInPresets();
                Save();
                HasDualConfigConflict = false;
                ReadOnlyPortableConfigPath = string.Empty;
            }
        }

        public FormatPreset SwitchPreset(string presetId)
        {
            lock (SyncRoot)
            {
                EnsureBuiltInPresets();
                FormatPreset target = FindPreset(presetId);
                if (target == null)
                {
                    target = FindPreset(FormatPreset.AgencyPracticeId);
                }
                _store.ActivePresetId = target.Id;
                Save();
                return target;
            }
        }

        public void SetNumberingMode(TitleNumberingMode mode)
        {
            lock (SyncRoot)
            {
                FormatPreset active = GetActivePreset();
                active.NumberingMode = mode;
                Save();
            }
        }

        public FormatPreset ResetActivePreset()
        {
            lock (SyncRoot)
            {
                FormatPreset active = GetActivePreset();
                FormatPreset replacement;
                if (string.Equals(active.Id, FormatPreset.Gb9704StrictId, StringComparison.OrdinalIgnoreCase))
                {
                    replacement = FormatPreset.CreateGb9704StrictDefault();
                }
                else if (string.Equals(active.Id, FormatPreset.CustomId, StringComparison.OrdinalIgnoreCase))
                {
                    replacement = FormatPreset.CreateCustomDefault();
                }
                else
                {
                    replacement = FormatPreset.CreateAgencyPracticeDefault();
                }

                for (int i = 0; i < _store.Presets.Count; i++)
                {
                    if (string.Equals(_store.Presets[i].Id, active.Id, StringComparison.OrdinalIgnoreCase))
                    {
                        _store.Presets[i] = replacement;
                        break;
                    }
                }
                Save();
                return replacement;
            }
        }

        public void ResetActivePageMetrics()
        {
            lock (SyncRoot)
            {
                FormatPreset active = GetActivePreset();
                active.TopMarginMm = 37f;
                active.BottomMarginMm = 35f;
                active.LeftMarginMm = 28f;
                active.RightMarginMm = 26f;
                active.FooterDistanceMm = 24.7f;
                active.LinesPerPage = 22;
                active.CharsPerLine = 28;
                active.UseGridLayout = true;
                active.UseFixedLineSpacing = true;
                active.LineSpacingPt = 28f;
                Save();
            }
        }

        public void Save()
        {
            lock (SyncRoot)
            {
                if (_store == null) _store = CreateDefaultStore();
                if (_store.SchemaVersion < UserPresetStore.CurrentSchemaVersion)
                {
                    _store.SchemaVersion = UserPresetStore.CurrentSchemaVersion;
                }

                string dir = Path.GetDirectoryName(_storePath);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                string tempPath = _storePath + ".tmp";
                using (FileStream fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
                using (XmlDictionaryWriter writer = JsonReaderWriterFactory.CreateJsonWriter(fs, Encoding.UTF8, true, true, "  "))
                {
                    DataContractJsonSerializer serializer = new DataContractJsonSerializer(typeof(UserPresetStore));
                    serializer.WriteObject(writer, _store);
                    writer.Flush();
                }

                if (File.Exists(_storePath))
                {
                    File.Delete(_storePath);
                }
                File.Move(tempPath, _storePath);
            }
        }
    }
}
