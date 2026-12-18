using System;
using System.IO;
using System.Text;

namespace OutlookOof.Scheduler.Logging
{
    public interface ILog
    {
        void Info(string message);
        void Warn(string message);
        void Error(string message, Exception exception = null);
    }

    /// <summary>
    /// Journal quotidien dans logs\scheduler-yyyyMMdd.log ; echo sur stderr si demande.
    /// </summary>
    public sealed class FileLog : ILog
    {
        private readonly object _gate = new object();
        private readonly string _directory;
        private readonly bool _echo;
        private readonly bool _verbose;

        public FileLog(string directory, bool echo, bool verbose = false)
        {
            _directory = directory;
            _echo = echo;
            _verbose = verbose;
        }

        public void Info(string message)
        {
            Write("INFO", message);
        }

        public void Warn(string message)
        {
            Write("WARN", message);
        }

        public void Error(string message, Exception exception = null)
        {
            var text = exception == null ? message : message + " | " + exception.GetType().Name + ": " + exception.Message;
            Write("ERROR", text);
        }

        private void Write(string level, string message)
        {
            var line = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " [" + level + "] " + message;
            lock (_gate)
            {
                try
                {
                    Directory.CreateDirectory(_directory);
                    var file = Path.Combine(_directory, "scheduler-" + DateTime.Now.ToString("yyyyMMdd") + ".log");
                    File.AppendAllText(file, line + Environment.NewLine, new UTF8Encoding(false));
                    CleanupOldLogs();
                }
                catch (Exception)
                {
                    // Le journal ne doit jamais faire echouer le planificateur.
                }

                if (_echo)
                {
                    Console.Error.WriteLine(line);
                }
            }
        }

        private void CleanupOldLogs()
        {
            try
            {
                var limit = DateTime.Now.AddDays(-30);
                foreach (var path in Directory.GetFiles(_directory, "scheduler-*.log"))
                {
                    if (File.GetLastWriteTime(path) < limit)
                    {
                        File.Delete(path);
                    }
                }
            }
            catch (Exception)
            {
                // Ignore.
            }
        }
    }
}
