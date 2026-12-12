using System;
using System.IO;
using System.Reflection;
using System.Diagnostics;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("SlideTIFF Setup")]
[assembly: AssemblyVersion("1.0.0.0")]

internal static class Setup {
    const string Name = "SlideTIFF";
    const string Prog = "SlideTIFF.PowerPoint";
    const string Clsid = "{71A99119-6CAE-472B-8AB7-DE44293A8A7B}";
    const string Class = "SlideTIFF.PowerPointAddin";
    const string Com = @"Software\Classes\CLSID\" + Clsid;
    const string Id = @"Software\Classes\" + Prog;
    const string Addin = @"Software\Microsoft\Office\PowerPoint\Addins\" + Prog;
    const string FileName = "SlideTIFF.dll";

    [STAThread]
    static int Main() {
        Application.EnableVisualStyles();
        try {
            string folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), Name);
            string file = Path.Combine(folder, FileName);
            var user = Registry.CurrentUser;
            bool installed = OwnRegistration(user, file);
            string action = installed ? "卸载" : "安装";
            string question = action + " SlideTIFF？\n\n仅影响当前用户的 64 位 PowerPoint。\n" + file;
            if (MessageBox.Show(question, Name, MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) return 0;
            if (Process.GetProcessesByName("POWERPNT").Length > 0)
                throw new InvalidOperationException("请保存工作并关闭 PowerPoint，再运行安装程序。");
            if (installed) Remove(user, file);
            else {
                foreach (string reference in OfficeLibraries) Assembly.Load(reference);
                Install(user, file);
            }
            MessageBox.Show(installed ? "SlideTIFF 已卸载。" : "安装完成。打开 PowerPoint，在“开始”选项卡找到 SlideTIFF。", Name);
            return 0;
        } catch (Exception e) {
            MessageBox.Show(e.Message, Name, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }

    static readonly string[] OfficeLibraries = {
        "office, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c",
        "Microsoft.Office.Interop.PowerPoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c",
        "Extensibility, Version=7.0.3300.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a"
    };

    static string Value(RegistryKey root, string key, string field) {
        using(var k = root.OpenSubKey(key)) return k == null ? null : k.GetValue(field) as string;
    }

    internal static bool OwnRegistration(RegistryKey root, string file) {
        string uri = new Uri(file).ToString();
        if (Value(root, Com + @"\InprocServer32", "CodeBase") == uri &&
            Value(root, Com + @"\InprocServer32", "Class") == Class &&
            Value(root, Id + @"\CLSID", "") == Clsid && Value(root, Addin, "FriendlyName") == Name)
            return true;
        foreach (string path in new[]{Com, Id, Addin})
            using(var k=root.OpenSubKey(path))
                if(k!=null) throw new InvalidOperationException("检测到同名注册项，已停止，未覆盖现有配置。");
        return false;
    }

    static void Set(RegistryKey root, string path, params object[] pairs) {
        using (var k = root.CreateSubKey(path))
            for (int i=0;i<pairs.Length;i+=2) k.SetValue((string)pairs[i],pairs[i+1]);
    }

    internal static void WritePayload(Stream input, string file) {
        string tmp = file+"."+Guid.NewGuid().ToString("N")+".tmp";
        bool created = false;
        try {
            using(var output=new FileStream(tmp, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                created = true;
                input.CopyTo(output);
            }
            File.Move(tmp, file);
            created = false;
        } finally {
            if(created) File.Delete(tmp);
        }
    }

    internal static void Install(RegistryKey root, string file) {
        if (OwnRegistration(root,file)) throw new InvalidOperationException("已安装 SlideTIFF。");
        Directory.CreateDirectory(Path.GetDirectoryName(file));
        using (var input = Assembly.GetExecutingAssembly().GetManifestResourceStream(FileName)) {
            if (input == null) throw new InvalidDataException("未找到内置组件。");
            WritePayload(input,file);
        }
        try {
            var assembly = AssemblyName.GetAssemblyName(file);
            Set(root, Com, "", Class);
            string server = Com + @"\InprocServer32";
            Set(root, server, "", "mscoree.dll", "ThreadingModel", "Both");
            foreach(string path in new[]{server,server+@"\"+assembly.Version})
                Set(root, path, "Class", Class, "Assembly", assembly.FullName,
                    "RuntimeVersion", "v4.0.30319", "CodeBase", new Uri(file).ToString());
            Set(root, Com+@"\ProgId", "", Prog);
            Set(root, Id, "", Class);
            Set(root, Id+@"\CLSID", "", Clsid);
            Set(root, Addin, "FriendlyName", Name, "Description", "PowerPoint 无损导出与批量压缩 TIFF", "LoadBehavior", 3);
        } catch {
            ClearEntries(root);
            File.Delete(file);
            throw;
        }
    }

    static void ClearEntries(RegistryKey root) {
        foreach(string key in new[]{Addin,Id,Com}) root.DeleteSubKeyTree(key,false);
    }

    internal static void Remove(RegistryKey root, string file) {
        if(!OwnRegistration(root,file)) throw new InvalidOperationException("未找到 SlideTIFF。");
        File.Delete(file);
        ClearEntries(root);
    }
}
