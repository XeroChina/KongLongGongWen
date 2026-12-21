using System;
using System.Diagnostics;
using MSWord = Microsoft.Office.Interop.Word;

namespace 公文排版.Services
{
    public static class WordTransaction
    {
        public static void Run(MSWord.Application app, string undoName, Action action, bool disableScreenUpdating = true)
        {
            if (action == null) return;
            if (app == null)
            {
                action();
                return;
            }

            bool prevScreenUpdating = true;
            bool screenUpdatingChanged = false;
            bool undoStarted = false;
            MSWord.UndoRecord undo = null;

            try
            {
                if (disableScreenUpdating)
                {
                    try
                    {
                        prevScreenUpdating = app.ScreenUpdating;
                        app.ScreenUpdating = false;
                        screenUpdatingChanged = true;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("WordTransaction.ScreenUpdating off: " + ex.Message);
                    }
                }

                try
                {
                    undo = app.UndoRecord;
                    if (undo != null)
                    {
                        undo.StartCustomRecord(string.IsNullOrEmpty(undoName) ? "公文排版操作" : undoName);
                        undoStarted = true;
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("WordTransaction.StartCustomRecord: " + ex.Message);
                }

                action();
            }
            finally
            {
                if (undoStarted && undo != null)
                {
                    try
                    {
                        undo.EndCustomRecord();
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("WordTransaction.EndCustomRecord: " + ex.Message);
                    }
                }

                if (screenUpdatingChanged)
                {
                    try
                    {
                        app.ScreenUpdating = prevScreenUpdating;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("WordTransaction.ScreenUpdating restore: " + ex.Message);
                    }
                }
            }
        }
    }
}
