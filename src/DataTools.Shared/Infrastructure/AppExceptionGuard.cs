using System;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using System.Windows;

namespace DataTools.Shared.Infrastructure
{
    /// <summary>
    /// 全局异常兜底。两个软件在 <c>App.OnStartup</c> 一开始调用一次 <see cref="Attach"/>，之后：
    /// <list type="bullet">
    /// <item>UI 线程上的未处理异常不再直接闪退，而是提示 + 记日志后继续运行；</item>
    /// <item>后台任务的未观察异常标记为已观察，避免进程退出时再抛；</item>
    /// <item>真正无法恢复的异常写进日志文件，便于事后定位。</item>
    /// </list>
    /// 日志位置：<c>%LOCALAPPDATA%\DataTools\crash.log</c>。
    /// </summary>
    public static class AppExceptionGuard
    {
        private static readonly object Sync = new();
        private static bool _attached;
        private static bool _reporting;

        public static string LogDirectory => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DataTools");

        public static string LogPath => Path.Combine(LogDirectory, "crash.log");

        public static void Attach(Application app, string appName)
        {
            lock (Sync)
            {
                if (_attached)
                    return;
                _attached = true;
            }

            app.DispatcherUnhandledException += (_, e) =>
            {
                // 关键：置为已处理，程序继续运行，用户最多只是这一次操作失败
                e.Handled = true;
                Report(appName, e.Exception, fatal: false);
            };

            AppDomain.CurrentDomain.UnhandledException += (_, e) =>
                Report(appName, e.ExceptionObject as Exception, fatal: true);

            TaskScheduler.UnobservedTaskException += (_, e) =>
            {
                e.SetObserved();
                Report(appName, e.Exception, fatal: false);
            };
        }

        private static void Report(string appName, Exception? ex, bool fatal)
        {
            if (ex == null)
                return;

            lock (Sync)
            {
                // 弹窗期间又出错时直接忽略，避免对话框套娃
                if (_reporting)
                    return;
                _reporting = true;
            }

            try
            {
                string logPath = AppendLog(appName, ex);

                string detail = ex.GetType().Name + "：" + ex.Message;
                string message = fatal
                    ? "程序遇到无法恢复的错误，即将关闭。\n\n" + detail
                    : "本次操作出错，已阻止其影响程序的其它部分，可以继续使用。\n\n" + detail;

                if (logPath.Length > 0)
                    message += "\n\n详细信息已记录到：\n" + logPath;

                // 致命错误多半发生在任意线程，此时弹窗可能卡住退出流程，只在 UI 线程上提示
                bool canShow = !fatal || (Application.Current?.Dispatcher.CheckAccess() ?? false);
                if (canShow)
                {
                    MessageBox.Show(message, appName + (fatal ? " - 严重错误" : " - 操作失败"),
                        MessageBoxButton.OK, fatal ? MessageBoxImage.Error : MessageBoxImage.Warning);
                }
            }
            catch
            {
                // 兜底逻辑绝不能再抛
            }
            finally
            {
                lock (Sync)
                    _reporting = false;
            }
        }

        /// <summary>把异常追加到日志文件，返回日志路径；写不进去时返回空字符串。</summary>
        private static string AppendLog(string appName, Exception ex)
        {
            try
            {
                string path = LogPath;
                Directory.CreateDirectory(LogDirectory);

                var sb = new StringBuilder();
                sb.AppendLine($"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {appName}");
                sb.AppendLine(ex.ToString());
                sb.AppendLine(new string('-', 70));
                File.AppendAllText(path, sb.ToString(), Encoding.UTF8);
                return path;
            }
            catch
            {
                return "";
            }
        }
    }
}
