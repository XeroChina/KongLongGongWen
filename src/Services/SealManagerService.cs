using System;
using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using MSWord = Microsoft.Office.Interop.Word;
using MSOffice = Microsoft.Office.Core;
using System.Windows.Forms;
using 公文排版.Models;

namespace 公文排版.Services
{
    /// <summary>
    /// Task C3 电子签章管理：口令核心为纯 C# 可离线测试（PBKDF2-SHA256 + 16 字节随机盐 + 固定时间比对）；
    /// Word 插入走 InlineShape→ConvertToShape 浮于文字上方，按预设宽度等比缩放。
    /// 安全边界：本密码锁仅防误盖/防临时借用，印章图片仍为明文存储，不防物理拷贝原图。
    /// </summary>
    public static class SealManagerService
    {
        private const int SaltSize = 16;
        private const int HashSize = 32;
        private const int Iterations = 100000;

        /// <summary>设置（或修改）印章口令：16 字节随机盐 + PBKDF2-SHA256 派生 32 字节哈希。</summary>
        public static void SetSealPassword(SealProfile profile, string plainPassword)
        {
            if (profile == null) return;
            string password = plainPassword ?? string.Empty;

            byte[] salt = new byte[SaltSize];
            using (RNGCryptoServiceProvider rng = new RNGCryptoServiceProvider())
            {
                rng.GetBytes(salt);
            }

            byte[] hash = DeriveHash(password, salt);
            profile.PasswordSalt = Convert.ToBase64String(salt);
            profile.PasswordHash = Convert.ToBase64String(hash);
            profile.IsProtected = true;
        }

        /// <summary>清除印章口令保护。</summary>
        public static void ClearSealPassword(SealProfile profile)
        {
            if (profile == null) return;
            profile.PasswordSalt = string.Empty;
            profile.PasswordHash = string.Empty;
            profile.IsProtected = false;
        }

        /// <summary>校验印章口令（固定时间异或循环比对，防止计时侧信道）。</summary>
        public static bool VerifySealPassword(SealProfile profile, string inputPassword)
        {
            if (profile == null) return false;
            if (!profile.IsProtected) return true;

            byte[] salt;
            byte[] expected;
            try
            {
                if (string.IsNullOrEmpty(profile.PasswordSalt) || string.IsNullOrEmpty(profile.PasswordHash))
                {
                    return false;
                }
                salt = Convert.FromBase64String(profile.PasswordSalt);
                expected = Convert.FromBase64String(profile.PasswordHash);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("SealManagerService.VerifySealPassword decode: " + ex.Message);
                return false;
            }

            if (salt.Length == 0 || expected.Length == 0) return false;

            byte[] actual = DeriveHash(inputPassword ?? string.Empty, salt);
            return FixedTimeEquals(expected, actual);
        }

        private static byte[] DeriveHash(string password, byte[] salt)
        {
            using (Rfc2898DeriveBytes derive = new Rfc2898DeriveBytes(password, salt, Iterations, HashAlgorithmName.SHA256))
            {
                return derive.GetBytes(HashSize);
            }
        }

        private static bool FixedTimeEquals(byte[] expected, byte[] actual)
        {
            if (expected == null || actual == null) return false;
            if (expected.Length != actual.Length) return false;
            int diff = 0;
            for (int i = 0; i < expected.Length; i++)
            {
                diff |= expected[i] ^ actual[i];
            }
            return diff == 0;
        }

        /// <summary>
        /// 在光标处插入电子印章：受保护印章需先校验口令；失败返回 false 并提示拦截。
        /// </summary>
        public static bool InsertSeal(MSWord.Application app, SealProfile profile, string inputPassword = null)
        {
            if (app == null || profile == null) return false;

            if (profile.IsProtected && !VerifySealPassword(profile, inputPassword))
            {
                MessageBox.Show("印章口令错误，已拦截盖章", "插入电子签章",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            string fullPath;
            try
            {
                fullPath = PresetService.Current.ResolveUserPath(profile.ImagePath);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("SealManagerService.InsertSeal resolve: " + ex.Message);
                fullPath = profile.ImagePath;
            }

            if (string.IsNullOrWhiteSpace(fullPath) || !System.IO.File.Exists(fullPath))
            {
                MessageBox.Show("未找到印章图片：\r\n" + (fullPath ?? string.Empty), "插入电子签章",
                    MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                return false;
            }

            float widthMm = profile.WidthMm > 0f ? profile.WidthMm : 42f;

            WordTransaction.Run(app, "插入电子签章:" + profile.Name, delegate
            {
                MSWord.InlineShape inline = app.Selection.Range.InlineShapes.AddPicture(fullPath, false, true);
                MSWord.Shape shape = inline.ConvertToShape();
                shape.LockAspectRatio = MSOffice.MsoTriState.msoTrue;
                shape.Width = app.MillimetersToPoints(widthMm);
                shape.WrapFormat.Type = MSWord.WdWrapType.wdWrapNone;
                shape.ZOrder(MSOffice.MsoZOrderCmd.msoBringInFrontOfText);

                app.StatusBar = "已插入电子签章：" + profile.Name;
            });
            return true;
        }
    }
}
