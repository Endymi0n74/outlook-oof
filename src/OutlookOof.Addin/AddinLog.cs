using System;
using System.IO;
using System.Text;
using OutlookOof.Core.Storage;

namespace OutlookOof.Addin
{
    public static class AddinLog
    {
        private static readonly object Gate = new object();

        public static void Write(string message)
        {
            try
            {
                lock (Gate)
                {
                    Directory.CreateDirectory(AppPaths.LogsDir);
                    var file = Path.Combine(AppPaths.LogsDir, "addin-" + DateTime.Now.ToString("yyyyMMdd") + ".log");
                    File.AppendAllText(file,
                        DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + message + Environment.NewLine,
                        new UTF8Encoding(false));
                }
            }
            catch (Exception)
            {
                // Le journal ne doit jamais casser l'add-in.
            }
        }

        public static void Error(string context, Exception exception)
        {
            Write("ERROR " + context + " : " + (exception == null ? "(null)" : exception.ToString()));
        }
    }
}
