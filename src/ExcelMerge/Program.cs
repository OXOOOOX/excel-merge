using System.Runtime.InteropServices;

namespace ExcelMerge;

internal static class Program
{
    internal const string AppName = "融合 Excel";
    internal const string InstallationAppName = "融合 Excel（安装图版）";

    [STAThread]
    private static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        if (args.Length == 1 && args[0] == "--refresh-shell")
        {
            SHChangeNotify(0x08000000, 0, IntPtr.Zero, IntPtr.Zero); // SHCNE_ASSOCCHANGED
            return 0;
        }

        if (args.Length > 0 && args[0] is "--merge" or "--merge-installation")
        {
            try
            {
                if (args.Length < 3)
                    throw new ArgumentException("用法：ExcelMerge.exe --merge 或 --merge-installation 输出.xlsx 源文件 [更多源文件]");

                var mode = args[0] == "--merge-installation" ? MergeMode.InstallationDrawing : MergeMode.Standard;
                WorkbookMerger.Merge(WorkbookMerger.GetSources(args.Skip(2)), args[1], mode);
                return 0;
            }
            catch (Exception error)
            {
                Console.Error.WriteLine(error.Message);
                return 1;
            }
        }

        try
        {
            if (args.Any(arg => arg.Equals("-Embedding", StringComparison.OrdinalIgnoreCase)))
            {
                ShellServer.Run();
            }
            else if (args.Length == 0)
            {
                using var picker = new OpenFileDialog
                {
                    Title = "选择要融合的表格",
                    Filter = $"支持的表格|{WorkbookMerger.FilePattern}",
                    Multiselect = true,
                };
                if (picker.ShowDialog() == DialogResult.OK)
                    Application.Run(CreateMergeWindow(picker.FileNames));
            }
            else
            {
                Application.Run(CreateMergeWindow(args));
            }
            return 0;
        }
        catch (Exception error)
        {
            ShowError(error.Message);
            return 1;
        }
    }

    internal static Form CreateMergeWindow(string[] selection, MergeMode mode = MergeMode.Standard) => new MergeWindow(selection, mode);

    internal static string? ChooseDestination(Form owner, string? folder, MergeMode mode)
    {
        using var dialog = new SaveFileDialog
        {
            Title = "保存融合结果",
            Filter = "Excel 工作簿 (*.xlsx)|*.xlsx",
            DefaultExt = "xlsx",
            AddExtension = true,
            CheckPathExists = true,
            OverwritePrompt = false,
            InitialDirectory = folder,
            FileName = $"{(mode == MergeMode.InstallationDrawing ? "安装图" : "融合结果")}_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx",
        };
        dialog.FileOk += (_, eventArgs) =>
        {
            if (File.Exists(dialog.FileName))
            {
                MessageBox.Show(owner, "该文件已存在，请换一个文件名。", owner.Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                eventArgs.Cancel = true;
            }
            else if (!Path.GetExtension(dialog.FileName).Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show(owner, "请选择 .xlsx 扩展名。", owner.Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                eventArgs.Cancel = true;
            }
        };
        return dialog.ShowDialog(owner) == DialogResult.OK ? dialog.FileName : null;
    }

    internal static void ShowError(string message, Form? owner = null) =>
        MessageBox.Show(owner, message, owner?.Text ?? AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);

    [DllImport("shell32.dll")]
    private static extern void SHChangeNotify(uint eventId, uint flags, IntPtr item1, IntPtr item2);
}
