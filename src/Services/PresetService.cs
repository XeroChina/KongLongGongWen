using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Xml;
using 公文排版.Models;

namespace 公文排版.Services
{
    public sealed class PresetService
    {
        private static readonly object SyncRoot = new object();
        private static PresetService _current;

        private readonly string _storePath;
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
                            _current = new PresetService(GetDefaultStorePath());
                        }
                    }
                }
                return _current;
            }
        }

        public PresetService(string storePath)
        {
            _storePath = storePath;
            Load();
        }

        public static string GetDefaultStorePath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(appData, "KongLongGongWen", "presets.json");
        }

        public string StorePath
        {
            get { return _storePath; }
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
                                EnsureBuiltInPresets();
                                return;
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
                Save();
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
                SchemaVersion = 1,
                ActivePresetId = FormatPreset.AgencyPracticeId,
                Presets = new List<FormatPreset>
                {
                    FormatPreset.CreateAgencyPracticeDefault(),
                    FormatPreset.CreateGb9704StrictDefault(),
                    FormatPreset.CreateCustomDefault()
                }
            };
            return store;
        }

        private void EnsureBuiltInPresets()
        {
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
                _store.Presets[i].EnsureDefaults();
            }

            if (string.IsNullOrWhiteSpace(_store.ActivePresetId) || FindPreset(_store.ActivePresetId) == null)
            {
                _store.ActivePresetId = FormatPreset.AgencyPracticeId;
            }
        }

        private FormatPreset FindPreset(string presetId)
        {
            if (_store == null || _store.Presets == null) return null;
            for (int i = 0; i < _store.Presets.Count; i++)
            {
                if (string.Equals(_store.Presets[i].Id, presetId, StringComparison.OrdinalIgnoreCase))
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
