using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OutlookOof.Addin.Ui
{
    internal static class NativeMethods
    {
        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();
    }

    /// <summary>Petit wrapper IWin32Window pour utiliser une fenetre externe (Outlook) comme proprietaire.</summary>
    public sealed class WindowWrapper : IWin32Window
    {
        public WindowWrapper(IntPtr handle)
        {
            Handle = handle;
        }

        public IntPtr Handle { get; }
    }
}
