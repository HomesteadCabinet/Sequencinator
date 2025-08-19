using System;
using System.Data;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Linq;
using System.Windows;
using ClosedXML.Excel;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;

namespace Sequencinator.Wpf;

/// <summary>
/// Interaction logic for MainWindow.xaml
/// </summary>
public partial class MainWindow : Window
{
    private MemoryStream? _workbookStream;
    private XLWorkbook? _workbook;
    private bool _suppressSelectionChanged;
    public MainWindow()
    {
        InitializeComponent();
    }

    private async void OnExportClick(object sender, RoutedEventArgs e)
    {
        try
        {
            StatusText.Text = "Connecting to database...";
            Logger.LogInfo("Load workbook clicked");

            var host = Environment.GetEnvironmentVariable("MICROVELLUM_DB_HOST") ?? "192.168.1.35";
            var user = Environment.GetEnvironmentVariable("MICROVELLUM_DB_USER") ?? "sa";
            var password = Environment.GetEnvironmentVariable("MICROVELLUM_DB_PASSWORD") ?? "H0m35te@d12!";
            var port = Environment.GetEnvironmentVariable("MICROVELLUM_DB_PORT") ?? "1435";
            var dbName = Environment.GetEnvironmentVariable("MICROVELLUM_DB_NAME") ?? "MicrovellumData";

            var connectionString = $"Server={host},{port};Database={dbName};User Id={user};Password={password};TrustServerCertificate=True;Encrypt=True;";

            Logger.LogInfo($"Connecting to {host}:{port}, DB={dbName}");
            byte[]? workbookBytes = await DatabaseExporter.FetchRandomWorkbookAsync(connectionString);

            if (workbookBytes == null || workbookBytes.Length == 0)
            {
                StatusText.Text = "No workbook data returned.";
                Logger.LogInfo("No workbook data returned");
                return;
            }

            Logger.LogInfo($"Workbook bytes length before decompress: {workbookBytes.Length}");
            var decompressed = BinaryCompression.DecompressIfCompressed(workbookBytes);
            Logger.LogInfo($"Workbook bytes length after decompress: {decompressed.Length}");

            _workbookStream?.Dispose();
            _workbook?.Dispose();
            _workbookStream = new MemoryStream(decompressed);
            Logger.LogInfo("Parsing workbook with ClosedXML");
            _workbook = new XLWorkbook(_workbookStream);

            SheetSelector.ItemsSource = _workbook.Worksheets;
            SheetSelector.DisplayMemberPath = nameof(IXLWorksheet.Name);
            SaveButton.IsEnabled = true;
            if (_workbook.Worksheets.Count > 0)
            {
                _suppressSelectionChanged = true;
                try
                {
                    SheetSelector.SelectedIndex = 0;
                }
                finally
                {
                    _suppressSelectionChanged = false;
                }
            }

            // Materialize first sheet into a DataTable and bind
            var firstSheet = _workbook.Worksheets.Worksheet(1);
            Logger.LogInfo($"Binding first sheet: '{firstSheet.Name}'");
            var table = ExcelToDataTable(firstSheet);
            WorkbookGrid.ItemsSource = table.DefaultView;

            StatusText.Text = $"Loaded {_workbook.Worksheets.Count} sheet(s).";
            Logger.LogInfo("Workbook loaded successfully");
        }
        catch (Exception ex)
        {
            StatusText.Text = $"Error: {ex.Message}";
            Logger.LogError("Load workbook failed", ex);
        }
    }
}

internal static class DatabaseExporter
{
    public static async System.Threading.Tasks.Task<byte[]?> FetchRandomWorkbookAsync(string connectionString)
    {
        await using var connection = new Microsoft.Data.SqlClient.SqlConnection(connectionString);
        await connection.OpenAsync();

        const string sql = "SELECT TOP 1 * FROM [Products] ORDER BY NEWID();";
        await using var command = new Microsoft.Data.SqlClient.SqlCommand(sql, connection);

        await using var reader = await command.ExecuteReaderAsync(CommandBehavior.SequentialAccess | CommandBehavior.SingleRow);
        if (!await reader.ReadAsync())
        {
            return null;
        }

        var ordinal = reader.GetOrdinal("workbook");
        if (reader.IsDBNull(ordinal))
        {
            return null;
        }

        // Try optimized path
        var sqlBytes = reader.GetSqlBytes(ordinal);
        if (!sqlBytes.IsNull)
        {
            return sqlBytes.Value;
        }

        // Fallback to stream
        using var stream = reader.GetStream(ordinal);
        using var ms = new MemoryStream();
        await stream.CopyToAsync(ms);
        return ms.ToArray();
    }
}

public partial class MainWindow
{
    private static System.Data.DataTable ExcelToDataTable(IXLWorksheet worksheet)
    {
        const int MaxColumns = 100; // hard safety cap
        const int MaxRows = 1000;   // hard safety cap

        Logger.LogInfo($"ExcelToDataTable: Starting processing for worksheet '{worksheet.Name}'");

        var dataTable = new System.Data.DataTable();

        try
        {
            var usedRange = worksheet.RangeUsed();
            if (usedRange == null)
            {
                Logger.LogInfo($"Worksheet '{worksheet.Name}': no used range");
                return dataTable;
            }

            var firstAddr = usedRange.RangeAddress.FirstAddress;
            var lastAddr = usedRange.RangeAddress.LastAddress;
            int totalCols = lastAddr.ColumnNumber - firstAddr.ColumnNumber + 1;
            int totalRows = lastAddr.RowNumber - firstAddr.RowNumber + 1; // includes header

            Logger.LogInfo($"Worksheet '{worksheet.Name}': processing {totalRows - 1} data rows, {totalCols} columns");

            // Use simple alpha headers (A, B, C, ..., Z, AA, AB, etc.)
            string GetAlphaHeader(int columnIndex)
            {
                if (columnIndex < 26)
                    return ((char)('A' + columnIndex)).ToString();
                else
                    return ((char)('A' + (columnIndex / 26) - 1)).ToString() + ((char)('A' + (columnIndex % 26))).ToString();
            }

            int columnCount = Math.Min(totalCols, MaxColumns);
            if (totalCols > MaxColumns)
            {
                Logger.LogInfo($"Capping columns to {MaxColumns} out of {totalCols}");
            }

            // Build headers using alpha naming (A, B, C, ..., Z, AA, AB, etc.)
            for (int offset = 0; offset < columnCount; offset++)
            {
                string name = GetAlphaHeader(offset);
                dataTable.Columns.Add(name);
            }

            // Rows after header
            int availableDataRows = Math.Max(0, totalRows - 1);
            int rowsToRead = Math.Min(availableDataRows, MaxRows);
            if (availableDataRows > MaxRows)
            {
                Logger.LogInfo($"Capping rows to {MaxRows} out of {availableDataRows}");
            }

            // Process rows efficiently
            int processedRows = 0;

            for (int r = 0; r < rowsToRead; r++)
            {
                try
                {
                    int rowNumber = firstAddr.RowNumber + 1 + r; // skip header

                    DataRow dataRow = dataTable.NewRow();

                    // Process cells efficiently
                    for (int offset = 0; offset < columnCount; offset++)
                    {
                        try
                        {
                            int colNumber = firstAddr.ColumnNumber + offset;

                            string cellValue = string.Empty;
                            IXLCell? cell = null;

                            try
                            {
                                cell = worksheet.Cell(rowNumber, colNumber);
                            }
                            catch
                            {
                                // Skip problematic cells
                                continue;
                            }

                            if (cell != null)
                            {
                                try
                                {
                                    // Check for formula without evaluation
                                    bool hasFormula = false;
                                    try
                                    {
                                        hasFormula = cell.HasFormula;
                                    }
                                    catch
                                    {
                                        hasFormula = false;
                                    }

                                    if (hasFormula)
                                    {
                                        try
                                        {
                                            var formulaA1 = cell.FormulaA1 ?? string.Empty;
                                            cellValue = string.IsNullOrEmpty(formulaA1) ? string.Empty : (formulaA1.StartsWith("=") ? formulaA1 : "=" + formulaA1);
                                        }
                                        catch
                                        {
                                            cellValue = string.Empty;
                                        }
                                    }
                                    else
                                    {
                                        try
                                        {
                                            var rawValue = cell.Value;
                                            cellValue = rawValue.ToString() ?? string.Empty;
                                        }
                                        catch
                                        {
                                            cellValue = string.Empty;
                                        }
                                    }
                                }
                                catch
                                {
                                    cellValue = string.Empty;
                                }
                            }

                            dataRow[offset] = cellValue;
                        }
                        catch
                        {
                            // Skip problematic cells
                            dataRow[offset] = string.Empty;
                        }
                    }

                    dataTable.Rows.Add(dataRow);
                    processedRows++;

                    // Log progress every 50 rows
                    if (r % 50 == 0 && r > 0)
                    {
                        Logger.LogInfo($"ExcelToDataTable: Processed {r + 1}/{rowsToRead} rows...");
                    }
                }
                catch (Exception rowEx)
                {
                    Logger.LogError($"Row {r + 1}: Failed to process entire row", rowEx);
                }
            }

            Logger.LogInfo($"Worksheet '{worksheet.Name}': completed {processedRows} rows, {dataTable.Columns.Count} columns");
            return dataTable;
        }
        catch (Exception ex)
        {
            Logger.LogError($"ExcelToDataTable: Critical error processing worksheet '{worksheet.Name}'", ex);
            // Return partial data instead of crashing
            return dataTable;
        }
    }

    private void OnSheetSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressSelectionChanged)
        {
            return;
        }

        if (SheetSelector?.SelectedItem is IXLWorksheet ws)
        {
            Logger.LogInfo($"OnSheetSelectionChanged: Loading worksheet '{ws.Name}'");

            try
            {
                var table = ExcelToDataTable(ws);

Logger.LogInfo($"OnSheetSelectionChanged: Successfully loaded '{ws.Name}' - {table.Rows.Count} rows, {table.Columns.Count} columns");

                WorkbookGrid.ItemsSource = table.DefaultView;
                StatusText.Text = $"Loaded sheet '{ws.Name}': {table.Rows.Count} rows, {table.Columns.Count} columns";
            }
            catch (Exception ex)
            {
                Logger.LogError($"OnSheetSelectionChanged: Failed to load worksheet '{ws.Name}'", ex);
StatusText.Text = $"Error loading sheet '{ws.Name}': {ex.Message}";
            }
        }
    }

    private void OnAutoGeneratingColumn(object? sender, DataGridAutoGeneratingColumnEventArgs e)
{
    // Since we're using simple alpha headers (A, B, C, etc.), we can use direct binding
    try
    {
        var header = e.PropertyName;
        if (string.IsNullOrEmpty(header)) return;

        // Use direct binding for alpha headers - they're safe for PropertyPath
        var binding = new Binding(header) { Mode = BindingMode.OneWay };
        if (e.Column is DataGridTextColumn textColumn)
        {
            textColumn.Binding = binding;
        }
        e.Column.Header = header;
    }
    catch (Exception ex)
    {
        Logger.LogError("OnAutoGeneratingColumn failed", ex);
    }
}

private void OnSaveClick(object sender, RoutedEventArgs e)
{
    try
    {
        if (_workbook == null)
        {
            StatusText.Text = "No workbook loaded";
            return;
        }

        // Persist the in-memory workbook (which wraps _workbookStream bytes) to a file
        var dialog = new Microsoft.Win32.SaveFileDialog
        {
            Title = "Export workbook",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx|All files (*.*)|*.*",
            FileName = "export.xlsx",
            AddExtension = true,
            DefaultExt = ".xlsx",
            OverwritePrompt = true
        };
        var result = dialog.ShowDialog(this);
        if (result != true)
        {
            return;
        }

        using var fs = new FileStream(dialog.FileName, FileMode.Create, FileAccess.Write, FileShare.None);
        _workbook.SaveAs(fs);
        fs.Flush(true);
        StatusText.Text = $"Saved: {dialog.FileName}";
        Logger.LogInfo($"Workbook exported to '{dialog.FileName}'");
    }
    catch (Exception ex)
    {
        StatusText.Text = $"Save failed: {ex.Message}";
        Logger.LogError("Save workbook failed", ex);
    }
}
}

internal static class BinaryCompression
{
    public static byte[] DecompressIfCompressed(byte[] data)
    {
        if (data == null || data.Length < 2)
        {
            return data ?? Array.Empty<byte>();
        }

        // Try GZip (1F 8B)
        if (data[0] == 0x1F && data[1] == 0x8B)
        {
            TryDecompress(() => new GZipStream(new MemoryStream(data, false), CompressionMode.Decompress, leaveOpen: false), out var gzOut);
            if (gzOut != null) return gzOut;
        }

        // Try zlib (78 01 / 78 5E / 78 9C / 78 DA)
        if (data[0] == 0x78 && (data[1] == 0x01 || data[1] == 0x5E || data[1] == 0x9C || data[1] == 0xDA))
        {
            // Skip 2-byte zlib header; DeflateStream expects raw DEFLATE blocks
            if (data.Length > 6)
            {
                TryDecompress(() => new DeflateStream(new MemoryStream(data, 2, data.Length - 2, false), CompressionMode.Decompress, leaveOpen: false), out var zlibOut);
                if (zlibOut != null) return zlibOut;
            }
        }

        // Try raw DEFLATE as a last resort
        TryDecompress(() => new DeflateStream(new MemoryStream(data, false), CompressionMode.Decompress, leaveOpen: false), out var deflateOut);
        if (deflateOut != null) return deflateOut;

        // If all attempts fail, return original bytes
        return data;
    }

    private static void TryDecompress(Func<Stream> streamFactory, out byte[]? decompressed)
    {
        decompressed = null;
        try
        {
            using var compressedStream = streamFactory();
            using var output = new MemoryStream();
            compressedStream.CopyTo(output);
            decompressed = output.ToArray();
        }
        catch
        {
            decompressed = null;
        }
    }
}
