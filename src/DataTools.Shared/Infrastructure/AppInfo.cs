using System;
using System.Reflection;

namespace DataTools.Shared.Infrastructure
{
    /// <summary>
    /// 读取程序集版本号（来自各 csproj 的 <c>&lt;Version&gt;</c>），用于在窗口标题栏显示。
    /// <para>
    /// 优先用 <see cref="AssemblyInformationalVersionAttribute"/>（形如 <c>1.1.0</c>，
    /// 若构建时带源码链接信息可能追加 <c>+提交号</c>，这里会截掉）；取不到再退回程序集版本前三段。
    /// </para>
    /// </summary>
    public static class AppInfo
    {
        /// <summary>取版本号，如 <c>1.1.0</c>。不传参数时用当前入口程序集。</summary>
        public static string VersionOf(Assembly? assembly = null)
        {
            assembly ??= Assembly.GetEntryAssembly() ?? typeof(AppInfo).Assembly;

            string? informational = assembly
                .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;
            if (!string.IsNullOrWhiteSpace(informational))
            {
                int plus = informational.IndexOf('+');
                return plus > 0 ? informational[..plus] : informational;
            }

            Version? version = assembly.GetName().Version;
            if (version == null)
                return "0.0.0";

            return $"{version.Major}.{version.Minor}.{Math.Max(version.Build, 0)}";
        }
    }
}
