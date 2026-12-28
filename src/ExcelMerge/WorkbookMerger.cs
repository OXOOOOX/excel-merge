using System.Globalization;
using System.Text;
using ClosedXML.Excel;
using ExcelDataReader;

namespace ExcelMerge;

internal enum MergeMode { Standard, InstallationDrawing }

internal static class WorkbookMerger
{
    public const string FilePattern = "*.xls;*.xlsx;*.csv;*.cvs;*.tsv";
    private const int MaxRows = 1_048_576;
    private const int MaxColumns = 16_384;
    private const int MaxSheetNameLength = 31;
    private const int InstallationNameColumn = 2;
    private const string AccessoriesSheetName = "配件";
    private static readonly string[] InstallationHeaders = { "序号", "编号", "名称", "规格", "特殊说明" };
    private static readonly double[] InstallationWidths = { 6, 18, 63, 77, 40 };
    private static readonly char[] NameSeparators = { '/', '／' };
    private static readonly HashSet<string> AccessoryNames = new(StringComparer.Ordinal)
    {
        "化学螺栓组", "长尾夹", "灌浆模板", "植筋胶药剂", "六角头螺栓组", "大垫圈",
        "六角头螺栓", "平垫圈", "弹簧垫圈", "1型六角螺母", "焊材",
    };

    public static string[] GetSources(IEnumerable<string> paths)
    {
        var sources = paths.Select(Path.GetFullPath)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(path => Path.GetFileName(path), StringComparer.OrdinalIgnoreCase)
            .ThenBy(path => path, StringComparer.OrdinalIgnoreCase)
            .ToArray();

        if (sources.Length == 0)
            throw new InvalidDataException("请选择至少一个表格文件。");

        foreach (var path in sources)
        {
            if (Path.GetExtension(path).ToLowerInvariant() is not (".xls" or ".xlsx" or ".csv" or ".cvs" or ".tsv"))
                throw new InvalidDataException($"不支持这个文件：{Path.GetFileName(path)}");
            if (!File.Exists(path))
                throw new FileNotFoundException($"找不到文件：{path}");
        }

        return sources;
    }

    public static SourceWorksheet[] InspectSources(string[] sources, MergeMode mode = MergeMode.Standard)
    {
        var worksheets = new List<SourceWorksheet>();
        foreach (var path in sources)
        {
            try
            {
                using var source = new WorkbookSource(path);
                do
                {
                    var header = source.ReadCurrentHeader();
                    var issue = mode == MergeMode.InstallationDrawing && header is not null
                        ? MatchInstallationColumns(header).Issue : null;
                    worksheets.Add(new SourceWorksheet(path, source.Index, source.Name, header is not null, issue, source.Stamp));
                } while (source.NextWorksheet());
            }
            catch (Exception error) when (error is not OutOfMemoryException)
            {
                throw new InvalidDataException($"无法读取「{Path.GetFileName(path)}」的工作表。\n{error.Message}", error);
            }
        }

        return worksheets.ToArray();
    }

    public static MergeResult Merge(string[] sources, string destination, MergeMode mode = MergeMode.Standard) =>
        Merge(InspectSources(sources, mode), destination, mode);

    public static MergeResult Merge(IReadOnlyList<SourceWorksheet> selection, string destination, MergeMode mode = MergeMode.Standard)
    {
        destination = Path.GetFullPath(destination);
        if (!Path.GetExtension(destination).Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("请使用 .xlsx 作为输出文件扩展名。");
        if (File.Exists(destination))
            throw new IOException("目标文件已存在，请换一个文件名。");

        using var workbook = new XLWorkbook();
        var isInstallation = mode == MergeMode.InstallationDrawing;
        var groups = new Dictionary<string, SheetGroup>(StringComparer.Ordinal);
        var sheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        SheetGroup? accessories = null;
        var usedSheets = 0;
        var emptySheets = 0;
        long dataRows = 0;

        foreach (var (worksheet, sheet) in ReadSelection(selection, mode))
        {
            if (sheet is null)
            {
                emptySheets++;
                continue;
            }

            if (!groups.TryGetValue(sheet.HeaderKey, out var group))
            {
                var name = UniqueSheetName(worksheet.Name, sheetNames);
                group = CreateOutputSheet(workbook, name, sheet.Header, isInstallation);
                groups.Add(sheet.HeaderKey, group);
            }

            foreach (var row in sheet.Rows)
            {
                var target = group;
                if (isInstallation && IsAccessory(row))
                {
                    if (accessories is null)
                    {
                        if (group.Worksheet.Name == AccessoriesSheetName)
                            group.Worksheet.Name = UniqueSheetName("安装图", sheetNames);
                        sheetNames.Add(AccessoriesSheetName);
                        accessories = CreateOutputSheet(workbook, AccessoriesSheetName, sheet.Header, isInstallation);
                    }
                    target = accessories;
                }
                target.AppendRow(row);
            }

            usedSheets++;
            dataRows += sheet.Rows.Count;
        }

        if (usedSheets == 0)
            throw new InvalidDataException("选中的文件没有可合并的工作表。");

        SaveNewWorkbook(workbook, destination);
        return new MergeResult(usedSheets, workbook.Worksheets.Count, emptySheets, dataRows);
    }

    private static bool IsAccessory(List<SourceCell> row) => row.Any(cell =>
        cell.Column == InstallationNameColumn && cell.Value is string name && AccessoryNames.Contains(name.Trim()));

    private static SheetGroup CreateOutputSheet(XLWorkbook workbook, string name, List<SourceCell> header, bool isInstallation)
    {
        var output = workbook.AddWorksheet(name);
        WriteRow(output, 1, header);
        output.SheetView.FreezeRows(1);
        if (isInstallation)
        {
            for (var column = 0; column < InstallationWidths.Length; column++)
                output.Column(column + 1).Width = InstallationWidths[column];
        }
        return new SheetGroup(output);
    }

    private static IEnumerable<(SourceWorksheet Worksheet, SourceSheet? Sheet)> ReadSelection(IReadOnlyList<SourceWorksheet> selection, MergeMode mode)
    {
        WorkbookSource? source = null;
        try
        {
            foreach (var worksheet in selection)
            {
                SourceSheet? sheet;
                try
                {
                    if (source is null || source.Path != worksheet.Path || source.Index >= worksheet.Index)
                    {
                        source?.Dispose();
                        source = null;
                        source = new WorkbookSource(worksheet.Path);
                    }

                    while (source.Index < worksheet.Index && source.NextWorksheet()) { }
                    var stamp = (source.Length, File.GetLastWriteTimeUtc(worksheet.Path));
                    if (stamp != worksheet.Stamp || source.Index != worksheet.Index || source.Name != worksheet.Name)
                        throw new InvalidDataException("源文件已更新，请重新打开「融合 Excel」后再选择工作表。");

                    sheet = source.ReadCurrentSheet(mode);
                    if ((source.Length, File.GetLastWriteTimeUtc(worksheet.Path)) != worksheet.Stamp)
                        throw new InvalidDataException("源文件在读取时发生了变化，请重新打开「融合 Excel」。");
                }
                catch (Exception error) when (error is not OutOfMemoryException)
                {
                    throw new InvalidDataException($"处理「{Path.GetFileName(worksheet.Path)} - {worksheet.Name}」时失败。\n{error.Message}", error);
                }

                yield return (worksheet, sheet);
            }
        }
        finally { source?.Dispose(); }
    }

    private static IExcelDataReader OpenTextReader(Stream input, string extension) =>
        ExcelReaderFactory.CreateCsvReader(input, new ExcelReaderConfiguration
        {
            FallbackEncoding = Encoding.GetEncoding("GB18030", EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback),
            AutodetectSeparators = extension == ".tsv" ? new[] { '\t' } : new[] { ',', ';' },
            TrimWhiteSpace = false,
        });

    private static SourceSheet? ReadSheet(IExcelDataReader reader, bool isTextFile, MergeMode mode)
    {
        var header = ReadHeader(reader, isTextFile);
        if (header is null)
            return null;

        int[]? installationColumns = null;
        if (mode == MergeMode.InstallationDrawing)
        {
            var (columns, issue) = MatchInstallationColumns(header);
            if (issue is not null)
                throw new InvalidDataException(issue);
            installationColumns = columns;
            header = InstallationHeaders.Select((title, column) => new SourceCell(column, title, null)).ToList();
        }

        var rows = new List<List<SourceCell>>();
        var width = header[header.Count - 1].Column + 1;

        while (reader.Read())
        {
            var cells = ReadRow(reader, isTextFile, installationColumns);
            if (cells.Count == 0)
                continue;

            if (installationColumns is null)
                width = Math.Max(width, cells[cells.Count - 1].Column + 1);
            rows.Add(cells);
        }

        if (width > MaxColumns)
            throw new InvalidDataException($"工作表超过 Excel 的 {MaxColumns:N0} 列上限。");

        var titles = new string?[width];
        foreach (var cell in header)
            titles[cell.Column] = Convert.ToString(cell.Value, CultureInfo.InvariantCulture)?.Trim();

        // Include column positions and unnamed columns with data. Length prefixes keep any header text unambiguous.
        var key = new StringBuilder();
        foreach (var title in titles)
            key.Append(title?.Length ?? 0).Append(':').Append(title);

        return new SourceSheet(header, rows, key.ToString());
    }

    private static List<SourceCell>? ReadHeader(IExcelDataReader reader, bool isTextFile)
    {
        while (reader.Read())
        {
            var cells = ReadRow(reader, isTextFile);
            if (cells.Any(cell => cell.Value is not string text || !string.IsNullOrWhiteSpace(text)))
                return cells;
        }
        return null;
    }

    private static List<SourceCell> ReadRow(IExcelDataReader reader, bool isTextFile, int[]? installationColumns = null)
    {
        var cells = new List<SourceCell>();
        var count = installationColumns?.Length ?? reader.FieldCount;
        for (var column = 0; column < count; column++)
        {
            var sourceColumn = installationColumns?[column] ?? column;
            if (sourceColumn >= reader.FieldCount)
                continue;
            var value = ReadValue(reader, isTextFile, sourceColumn);
            if (value is null or "")
                continue;

            if (installationColumns is not null && column == InstallationNameColumn && value is string name)
            {
                var separator = name.IndexOfAny(NameSeparators);
                if (separator >= 0)
                    value = name.Substring(0, separator);
            }

            var format = value is double or int or DateTime or TimeSpan
                ? reader.GetNumberFormatString(sourceColumn)
                : null;
            cells.Add(new SourceCell(column, value, format));
        }
        return cells;
    }

    private static (int[] Columns, string? Issue) MatchInstallationColumns(List<SourceCell> header)
    {
        var columns = Enumerable.Repeat(-1, InstallationHeaders.Length).ToArray();
        foreach (var cell in header)
        {
            if (cell.Value is not string title)
                continue;
            title = title.Trim();
            var index = title == "行号" ? 0 : Array.IndexOf(InstallationHeaders, title);
            if (index < 0)
                continue;
            if (columns[index] >= 0)
                return (columns, $"安装图所需的「{InstallationHeaders[index]}」列重复。序号列可使用「行号」或「序号」。");
            columns[index] = cell.Column;
        }

        var missing = InstallationHeaders.Where((_, index) => columns[index] < 0).ToArray();
        return (columns, missing.Length == 0 ? null : $"缺少安装图所需列：{string.Join("、", missing)}。序号列可使用「行号」或「序号」。");
    }

    private static object? ReadValue(IExcelDataReader reader, bool isTextFile, int column)
    {
        if (!isTextFile && reader.GetCellError(column) is { } cellError)
            return ToExcelError(cellError);
        var value = reader.GetValue(column);
        return value is DBNull ? null : value;
    }

    private static XLError ToExcelError(CellError error) => (byte)error switch
    {
        0x00 => XLError.NullValue,
        0x07 => XLError.DivisionByZero,
        0x0F => XLError.IncompatibleValue,
        0x17 => XLError.CellReference,
        0x1D => XLError.NameNotRecognized,
        0x24 => XLError.NumberInvalid,
        _ => XLError.NoValueAvailable,
    };

    private static void WriteRow(IXLWorksheet sheet, int row, List<SourceCell> values)
    {
        foreach (var source in values)
        {
            var cell = sheet.Cell(row, source.Column + 1);
            cell.Value = XLCellValue.FromObject(source.Value, CultureInfo.InvariantCulture);
            if (!string.IsNullOrEmpty(source.NumberFormat))
                cell.Style.NumberFormat.Format = source.NumberFormat;
        }
    }

    private static string UniqueSheetName(string desired, HashSet<string> used)
    {
        var clean = new string(desired.Select(character =>
            "[]:*?/\\".Contains(character) || char.IsControl(character) ? '_' : character).ToArray()).Trim(' ', '\'');
        if (clean.Length == 0 || clean.Equals("History", StringComparison.OrdinalIgnoreCase))
            clean = "工作表";

        var name = TruncateSheetName(clean, MaxSheetNameLength).TrimEnd('\'');
        for (var number = 2; !used.Add(name); number++)
        {
            var suffix = $" ({number})";
            name = TruncateSheetName(clean, MaxSheetNameLength - suffix.Length) + suffix;
        }

        return name;
    }

    private static string TruncateSheetName(string value, int length)
    {
        if (value.Length <= length)
            return value;
        return value.Substring(0, char.IsHighSurrogate(value[length - 1]) ? length - 1 : length);
    }

    private static void SaveNewWorkbook(XLWorkbook workbook, string destination)
    {
        var folder = Path.GetDirectoryName(destination)!;
        var temporary = Path.Combine(folder, $".ExcelMerge-{Guid.NewGuid():N}.tmp");
        try
        {
            using (var file = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
                workbook.SaveAs(file);

            File.Move(temporary, destination);
        }
        finally
        {
            if (File.Exists(temporary))
                File.Delete(temporary);
        }
    }

    private sealed class WorkbookSource : IDisposable
    {
        private readonly FileStream stream;
        private readonly IExcelDataReader? reader;
        private readonly bool isTextFile;

        public string Path { get; }
        public int Index { get; private set; }
        public string Name => isTextFile ? System.IO.Path.GetFileNameWithoutExtension(Path) : reader!.Name;
        public long Length => stream.Length;
        public (long Length, DateTime Modified) Stamp { get; }

        public WorkbookSource(string path)
        {
            Path = path;
            stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            try
            {
                Stamp = (stream.Length, File.GetLastWriteTimeUtc(path));
                var extension = System.IO.Path.GetExtension(path).ToLowerInvariant();
                isTextFile = extension is ".csv" or ".cvs" or ".tsv";
                if (!isTextFile || stream.Length > 0)
                    reader = isTextFile ? OpenTextReader(stream, extension) : ExcelReaderFactory.CreateReader(stream);
            }
            catch
            {
                stream.Dispose();
                throw;
            }
        }

        public bool NextWorksheet()
        {
            if (reader?.NextResult() != true)
                return false;
            Index++;
            return true;
        }

        public List<SourceCell>? ReadCurrentHeader() => reader is null ? null : ReadHeader(reader, isTextFile);

        public SourceSheet? ReadCurrentSheet(MergeMode mode) => reader is null ? null : ReadSheet(reader, isTextFile, mode);

        public void Dispose()
        {
            reader?.Dispose();
            stream.Dispose();
        }
    }

    private readonly struct SourceCell
    {
        public int Column { get; }
        public object Value { get; }
        public string? NumberFormat { get; }

        public SourceCell(int column, object value, string? numberFormat)
        {
            Column = column;
            Value = value;
            NumberFormat = numberFormat;
        }
    }

    private sealed class SourceSheet
    {
        public List<SourceCell> Header { get; }
        public List<List<SourceCell>> Rows { get; }
        public string HeaderKey { get; }

        public SourceSheet(List<SourceCell> header, List<List<SourceCell>> rows, string headerKey)
        {
            Header = header;
            Rows = rows;
            HeaderKey = headerKey;
        }
    }

    private sealed class SheetGroup
    {
        private int nextRow = 2;
        public IXLWorksheet Worksheet { get; }

        public SheetGroup(IXLWorksheet worksheet) => Worksheet = worksheet;

        public void AppendRow(List<SourceCell> row)
        {
            if (nextRow > MaxRows)
                throw new InvalidDataException($"输出工作表「{Worksheet.Name}」超过 Excel 的 {MaxRows:N0} 行上限（含标题）。");
            WriteRow(Worksheet, nextRow++, row);
        }
    }
}

internal sealed class SourceWorksheet
{
    public string Path { get; }
    public int Index { get; }
    public string Name { get; }
    public bool HasHeader { get; }
    public string? SelectionIssue { get; }
    public bool CanSelect => HasHeader && SelectionIssue is null;
    public (long Length, DateTime Modified) Stamp { get; }

    public SourceWorksheet(string path, int index, string name, bool hasHeader, string? selectionIssue, (long Length, DateTime Modified) stamp)
    {
        Path = path;
        Index = index;
        Name = name;
        HasHeader = hasHeader;
        SelectionIssue = selectionIssue;
        Stamp = stamp;
    }
}

internal sealed class MergeResult
{
    public int SourceSheets { get; }
    public int OutputSheets { get; }
    public int EmptySheets { get; }
    public long Rows { get; }

    public MergeResult(int sourceSheets, int outputSheets, int emptySheets, long rows)
    {
        SourceSheets = sourceSheets;
        OutputSheets = outputSheets;
        EmptySheets = emptySheets;
        Rows = rows;
    }
}
