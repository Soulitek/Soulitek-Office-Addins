using System;
using System.Runtime.InteropServices;
using System.Text;

/// Reads the text of a message box, so that a macro error does not block the test run.
public static class Dialogs
{
    delegate bool Visit(IntPtr window, IntPtr unused);
    [DllImport("user32.dll")] static extern bool EnumWindows(Visit visit, IntPtr unused);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, Visit visit, IntPtr unused);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder name, int size);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr window, StringBuilder text, int size);

    public static string TextOf(uint process)
    {
        string found = "";
        EnumWindows((window, _) =>
        {
            uint owner;
            GetWindowThreadProcessId(window, out owner);
            var name = new StringBuilder(100);
            GetClassName(window, name, 100);
            if (owner != process || name.ToString() != "#32770") return true;
            EnumChildWindows(window, (child, __) => { found += Text(child) + " "; return true; }, IntPtr.Zero);
            found = Text(window) + ": " + found.Trim();
            return false;
        }, IntPtr.Zero);
        return found;
    }

    static string Text(IntPtr window)
    {
        var text = new StringBuilder(1000);
        GetWindowText(window, text, 1000);
        return text.ToString();
    }
}
