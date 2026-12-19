using System.Runtime.InteropServices;

namespace Xlflow.ExcelBridge.Tests;

public sealed class NonRootPermissionFactAttribute : FactAttribute
{
    public NonRootPermissionFactAttribute()
    {
        if (!OperatingSystem.IsWindows() && IsRoot(EffectiveUID()))
        { Skip = "POSIX mode bits do not establish a denied rename for effective UID 0"; }
    }
    internal static bool IsRoot(uint effectiveUID) => effectiveUID == 0;
    [DllImport("libc", EntryPoint = "geteuid")]
    private static extern uint EffectiveUID();
}
