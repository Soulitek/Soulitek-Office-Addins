using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;

/// <summary>
/// Loads the add-in the way Outlook does: from another folder, by its path, without settings of its own.
/// OutsideProgram.exe [folder of the add-in] [PDF to make] [files]
/// </summary>
internal static class Program
{
    private static int Main(string[] args)
    {
        var areaType = Assembly.LoadFrom(Path.Combine(args[0], "AllToOnePdf.dll")).GetType("AllToOnePdf.ClosedArea", true);
        using (var area = (IDisposable)Activator.CreateInstance(areaType))
        {
            var maker = areaType.GetProperty("Maker");
            object Call(string name, params object[] values) => maker.PropertyType.GetMethod(name).Invoke(maker.GetValue(area), values);

            Call("Begin");
            foreach (var file in args.Skip(2))
                Console.WriteLine(Path.GetFileName(file) + ": " + Call("Add", file, 0));
            Call("Save", args[1]);
        }
        Console.WriteLine("bits: " + IntPtr.Size * 8);
        Console.WriteLine("peak MB: " + Process.GetCurrentProcess().PeakPagedMemorySize64 / 1024 / 1024);
        Console.WriteLine("loaded: " + string.Join(" ", AppDomain.CurrentDomain.GetAssemblies().Select(file => file.GetName().Name)));
        return 0;
    }
}
