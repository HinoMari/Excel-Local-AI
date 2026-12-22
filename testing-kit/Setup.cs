using System;
using System.IO;
using System.Runtime.InteropServices;

internal static class Setup {
    [STAThread]
    static int Main(string[] args) {
        bool remove = args.Length == 1 && args[0] == "/uninstall";
        if (args.Length != 0 && !remove) return 2;
        string folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelLocalAI-2.1-preview");
        string[] names = {"ExcelLocalAI21.xlam", "ExcelLocalAI.exe"};
        string target = Path.Combine(folder, names[0]);
        dynamic excel = null;
        dynamic book = null;
        try {
            if (!remove) {
                Directory.CreateDirectory(folder);
                foreach (string name in names)
                    File.Copy(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,name), Path.Combine(folder,name),true);
            }
            excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application",true));
            book = excel.Workbooks.Add();
            dynamic addin = null;
            foreach (dynamic item in excel.AddIns)
                if (String.Equals((string)item.FullName,target,StringComparison.OrdinalIgnoreCase)) addin = item;
            if (!remove && addin == null) addin = excel.AddIns.Add(target,false);
            if (addin != null) {
                if (!String.Equals((string)addin.FullName,target,StringComparison.OrdinalIgnoreCase))
                    throw new IOException("Another add-in uses the same name.");
                addin.Installed = !remove;
                if ((bool)addin.Installed == remove) throw new IOException("Excel registration failed.");
            }
            book.Close(false);
            book = null;
            excel.Quit();
            Marshal.FinalReleaseComObject(excel);
            excel = null;
            if (remove) foreach (string name in names) File.Delete(Path.Combine(folder,name));
            Console.WriteLine(remove ? "Removed." : "Installed.");
            return 0;
        } catch (Exception error) {
            Console.Error.WriteLine(error.Message);
            return 1;
        } finally {
            if (book != null) book.Close(false);
            if (excel != null) excel.Quit();
        }
    }
}
