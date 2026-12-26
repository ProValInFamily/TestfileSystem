using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;
using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Forms;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using DataGrid = System.Windows.Controls.DataGrid;
using MessageBox = System.Windows.Forms.MessageBox;
using Orientation = System.Windows.Controls.Orientation;
using Text = DocumentFormat.OpenXml.Spreadsheet.Text;
using Word = Microsoft.Office.Interop.Word;


namespace TestfileSistem
{
    public partial class MainWindow : Window
    {
        private string _currentFile;
        private List<ExcelSheet> _currentSheets;
        public MainWindow()
        {
            InitializeComponent();
            ShowTreeLoad();
        }

        [DllImport("shell32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SHGetFileInfo(string pszPath, uint dwFileAttributes, out SHFILEINFO psfi, uint cbFileInfo, uint uFlags);
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Auto)]
        private struct SHFILEINFO
        {
            public IntPtr hIcon;
            public int iIcon;
            public uint dwAttributes;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
            public string szDisplayName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)]
            public string szTypeName;
        }

        private const uint SHGFI_ICON = 0x000000100;
        private const uint SHGFI_SMALLICON = 0x000000001;
        private const uint SHGFI_USEFILEATTRIBUTES = 0x000000010;

        private void BrowseButton_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new FolderBrowserDialog
            {
                Description = "Выберите папку",               
                ShowNewFolderButton = true
            };

            if (Directory.Exists(FolderPathBox.Text))
            {
                dialog.SelectedPath = FolderPathBox.Text;
            }              

            if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                FolderPathBox.Text = dialog.SelectedPath;
            }                    
        }

        private void LoadButton_Click(object sender, RoutedEventArgs e)
        {
            string input = FolderPathBox.Text.Trim();
            StatusText.Text = "";
            FolderTreeView.Items.Clear();
            EditorBox.Text = "";
            _currentFile = null;

            if (string.IsNullOrEmpty(input))
            {
                StatusText.Text = "Укажите путь к папке";
                return;
            }

            string folderPath = input;
            if (!Path.IsPathRooted(input))
            {
                folderPath = Path.Combine(AppContext.BaseDirectory, input);
            }                    

            try
            {
                if (!Directory.Exists(folderPath))
                {
                    throw new DirectoryNotFoundException("Папка не найдена: " + folderPath);
                }                   

                TreeViewItem root = BuildNode(new DirectoryInfo(folderPath));
                root.IsExpanded = true;
                FolderTreeView.Items.Add(root);
                StatusText.Text = "Дерево построено: " + folderPath;
            }
            catch (Exception ex)
            {
                StatusText.Text = "Ошибка: " + ex.Message;
            }
        }

        private TreeViewItem BuildNode(FileSystemInfo info)
        {
            TreeViewItem node = new TreeViewItem();
            node.Header = info.Name;
            node.Tag = info;

            StackPanel headerPanel = new StackPanel { Orientation = Orientation.Horizontal };

            ImageSource icon = null;
            if (info is DirectoryInfo)
            {
                icon = GetIcon(info.FullName, true);
            }
            else if (info is FileInfo fileInfo)
            {
                icon = GetIcon(fileInfo.FullName, false);
            }

            if (icon != null)
            {
                headerPanel.Children.Add(new Image
                {
                    Source = icon,
                    Width = 16,
                    Height = 16,
                    Margin = new Thickness(0, 0, 5, 0)
                });
            }

            headerPanel.Children.Add(new TextBlock { Text = info.Name, VerticalAlignment = VerticalAlignment.Center });
            node.Header = headerPanel;

            if (info is DirectoryInfo dir)
            {
                try
                {
                    foreach (DirectoryInfo sub in dir.GetDirectories().OrderBy(d => d.Name))
                    {
                        node.Items.Add(BuildNode(sub));
                    }
                    
                    foreach (FileInfo file in dir.GetFiles().OrderBy(f => f.Name))
                    {
                        node.Items.Add(BuildNode(file));
                    }                        
                }
                catch (UnauthorizedAccessException) { }
            }
            return node;
        }

        private ImageSource GetIcon(string path, bool isFolder)
        {
            SHFILEINFO shfi = new SHFILEINFO();
            uint flags = SHGFI_ICON | SHGFI_SMALLICON;

            if (File.Exists(path) && Directory.Exists(path))
            {
                flags |= SHGFI_USEFILEATTRIBUTES;
            }                

            IntPtr result = SHGetFileInfo(path, isFolder ? 0x10u : 0x80u, out shfi, (uint)Marshal.SizeOf(shfi), flags);
            if (result == IntPtr.Zero || shfi.hIcon == IntPtr.Zero) return null;

            try
            {
                return Imaging.CreateBitmapSourceFromHIcon( shfi.hIcon, Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());
            }
            finally
            {
                DestroyIcon(shfi.hIcon);
            }
        }

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern bool DestroyIcon(IntPtr handle);

        private void SaveButton_Click(object sender, RoutedEventArgs e)
        {
            if (_currentFile == null)
            {
                StatusText.Text = "Файл не выбран";
                return;
            }                 
            
            string ext = Path.GetExtension(_currentFile).ToLowerInvariant();
            if (ext == ".docx")
            {
                SaveDocx(_currentFile);
                return;
            }

            else if (ext == ".xlsx")
            {
                SaveXlsx(_currentFile);
                return;
            }

            try
            {
                File.WriteAllText(_currentFile, EditorBox.Text);
                StatusText.Text = "Сохранено: " + Path.GetFileName(_currentFile) + " (" + DateTime.Now.ToString("HH:mm:ss") + ")";
            }
            catch (Exception ex)
            {
                StatusText.Text = "Ошибка сохранения: " + ex.Message;
            }
        }

        private void SaveDocx(string filePath)
        {
            string fullpath = _currentFile;
            var wordApp = new Word.Application();
            wordApp.Visible = false;
            try
            {
                var wordDocument = wordApp.Documents.Open(fullpath);
                wordDocument.Activate();
                wordDocument.Content.Text = EditorBox.Text;
                wordDocument.SaveAs2(fullpath);
                wordDocument.Close();
                StatusText.Text = "Сохранено: " + fullpath;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Произошла ошибка!!!" + ex.Message);
            }
            finally
            {
                wordApp.Quit();
            }
        }

        private void SaveXlsx(string filePath)
        {
            using (SpreadsheetDocument doc = SpreadsheetDocument.Open(filePath, true))
            {
                WorkbookPart wbPart = doc.WorkbookPart;
                if (wbPart == null) return;

                SharedStringTablePart sstPart = wbPart.SharedStringTablePart;

                if (sstPart == null)
                {
                    sstPart = wbPart.AddNewPart<SharedStringTablePart>();
                    sstPart.SharedStringTable = new SharedStringTable();
                }

                SharedStringTable sst = sstPart.SharedStringTable;
                var sheetsByName = new Dictionary<string, DataTable>();
                foreach (TabItem tab in ExcelTabControl.Items)
                {
                    if (tab.Content is DataGrid grid &&  grid.ItemsSource is DataView view)
                    {
                        sheetsByName[tab.Header?.ToString() ?? ""] = view.Table;
                    }
                }

                foreach (Sheet sheet in wbPart.Workbook.Descendants<Sheet>())
                {
                    if (!sheetsByName.TryGetValue(sheet.Name?.Value ?? "", out DataTable table))
                        continue;

                    WorksheetPart wsPart = (WorksheetPart)wbPart.GetPartById(sheet.Id);
                    Worksheet worksheet = wsPart.Worksheet;

                    SheetData oldData = worksheet.Elements<SheetData>().FirstOrDefault();
                    var newData = new SheetData();

                    int rowIndex = 1;
                    foreach (DataRow dataRow in table.Rows)
                    {
                        var newRow = new Row { RowIndex = (uint)rowIndex };
                        int colIndex = 1;

                        foreach (DataColumn column in table.Columns)
                        {
                            string value = dataRow[column]?.ToString() ?? "";
                            string cellRef = GetColumnName(colIndex) + rowIndex;

                            Cell cell = new Cell { CellReference = cellRef };

                            if (string.IsNullOrEmpty(value))
                            {                                
                                cell.DataType = CellValues.String;
                                cell.CellValue = new CellValue("");
                            }
                            else if (double.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out double number))
                            {                            
                                cell.CellValue = new CellValue(number.ToString(CultureInfo.InvariantCulture));
                            }
                            else
                            {
                                int sstIndex = GetOrAddSharedString(sst, value);
                                cell.DataType = CellValues.SharedString;
                                cell.CellValue = new CellValue(sstIndex.ToString());
                            }
                            newRow.AppendChild(cell);
                            colIndex++;
                        }
                        newData.AppendChild(newRow);
                        rowIndex++;
                    }

                    if (oldData != null)
                    {
                        worksheet.ReplaceChild(newData, oldData);
                    }                   
                    else
                    {
                        worksheet.AppendChild(newData);
                    }                  
                    worksheet.Save();
                }
                sst.Save();
                wbPart.Workbook.Save();
            }
            StatusText.Text = "Сохранено: " + filePath;
        }

        private static int GetOrAddSharedString(SharedStringTable sst, string text)
        {
            int index = 0;
            foreach (SharedStringItem item in sst.Elements<SharedStringItem>())
            {
                if (item.InnerText == text) return index;
                index++;
            }
            sst.AppendChild(new SharedStringItem(new Text(text)));
            return index;
        }

        private static string GetColumnName(int index)
        {
            string result = "";
            while (index > 0)
            {
                int rem = (index - 1) % 26;
                result = (char)('A' + rem) + result;
                index = (index - 1) / 26;
            }
            return result;
        }

        private void FolderTreeView_SelectedItemChanged(object sender, RoutedPropertyChangedEventArgs<object> e)
        {
            TreeViewItem selected = FolderTreeView.SelectedItem as TreeViewItem;
            if (selected == null || !(selected.Tag is FileInfo fileInfo))
                return;  
            try
            {
                _currentFile = fileInfo.FullName;
                string ext = fileInfo.Extension.ToLowerInvariant();

                if (ext == ".xlsx")
                {                    
                    ShowExcel(fileInfo.FullName);
                }
                else if (ext == ".docx")
                {
                    ShowText(ReadDocxText(fileInfo.FullName));                    
                }
                else
                {
                    ShowText(File.ReadAllText(fileInfo.FullName));                     
                }

                ShowStats(EditorBox.Text);
                StatusText.Text = "Открыт: " + fileInfo.Name;
                //StatusText.Text = $"DEDUG: EXT={ext}, file={fileInfo.Name}";
            }
            catch (Exception ex)
            {
                EditorBox.Text = "";
                StatusText.Text = "Ошибка чтения: " + ex.Message;
                _currentFile = null;
            }
        }

        private string ReadDocxText(string filePath)
        {
            using (WordprocessingDocument doc = WordprocessingDocument.Open(filePath, false))
            {
                Body body = doc.MainDocumentPart?.Document?.Body;
                if (body == null) return "";
                return string.Join(Environment.NewLine, body.Descendants<Paragraph>().Select(p => p.InnerText));
            }
        }

        private void ShowStats(string text)
        {
            if (text == null) text = "";
            int totalChars = text.Length;
            int spaces = text.Count(c => c == ' ');
            int whitespace = text.Count(char.IsWhiteSpace);
            int words = text.Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).Length;
            int lines = text.Length == 0 ? 0 : text.Split('\n').Length;
            StatusText.Text = string.Format("Символов: {0} | Пробелов: {1} | Пробельных: {2} | Слов: {3} | Строк: {4}", totalChars, spaces, whitespace, words, lines);
        }

        private void ShowText(string text)
        {
            EditorBox.Text = text;
            EditorBox.Visibility = Visibility.Visible;
            ExcelTabControl.Visibility = Visibility.Collapsed;
            ExcelTabControl.Items.Clear();
            ShowStats(text);
        }

        private void ShowExcel(string filePath)
        {
            EditorBox.Visibility = Visibility.Collapsed;
            ExcelTabControl.Visibility = Visibility.Visible;

            var sheets = ReadXlsxSheets(filePath);

            foreach (var sheet in sheets)
            {               
                var grid = new DataGrid
                {
                    ItemsSource = sheet.Data.DefaultView,
                    AutoGenerateColumns = true,
                    IsReadOnly = false,
                    CanUserAddRows = false,
                    HeadersVisibility = DataGridHeadersVisibility.All,
                    GridLinesVisibility = DataGridGridLinesVisibility.All
                };

                ExcelTabControl.Items.Add(new TabItem
                {
                    Header = sheet.Name,
                    Content = grid
                });
            }
            int totalRows = sheets.Sum(s => s.Data.Rows.Count);
            int totalCells = sheets.Sum(s => s.Data.Rows.Count * s.Data.Columns.Count);
            StatusText.Text = $"Листов: {sheets.Count} | Строк всего: {totalRows} | Ячеек: {totalCells}";
        }

        private List<ExcelSheet> ReadXlsxSheets(string filePath)
        {
            var result = new List<ExcelSheet>();

            using (SpreadsheetDocument doc = SpreadsheetDocument.Open(filePath, false))
            {
                WorkbookPart wbPart = doc.WorkbookPart;
                if (wbPart == null) return result;

                SharedStringTable sharedStrings = wbPart.SharedStringTablePart?.SharedStringTable;

                foreach (Sheet sheet in wbPart.Workbook.Descendants<Sheet>())
                {
                    WorksheetPart wsPart = (WorksheetPart)wbPart.GetPartById(sheet.Id);
                    SheetData sheetData = wsPart.Worksheet.Elements<SheetData>().FirstOrDefault();

                    var table = new DataTable(sheet.Name);

                    if (sheetData == null)
                    {
                        result.Add(new ExcelSheet { Name = sheet.Name, Data = table });
                        continue;
                    }

                    var rows = sheetData.Elements<Row>().ToList();
                    int maxCols = 0;
                    foreach (var r in rows)
                    {
                        int count = GetColumnCount(r);
                        if (count > maxCols)
                        { 
                            maxCols = count; 
                        }
                    }

                    for (int i = 0; i < maxCols; i++)
                    {
                        table.Columns.Add("Column" + (i + 1), typeof(string));
                    }                        

                    foreach (Row row in rows)
                    {
                        var values = new string[maxCols];
                        for (int i = 0; i < maxCols; i++)
                        {
                            values[i] = "";
                        }

                        foreach (Cell cell in row.Elements<Cell>())
                        {
                            int idx = GetColumnIndex(cell.CellReference?.Value);
                            if (idx >= 0 && idx < maxCols)
                            {
                                values[idx] = GetCellValue(cell, sharedStrings);
                            }                                
                        }
                        table.Rows.Add(values);
                    }
                    result.Add(new ExcelSheet { Name = sheet.Name, Data = table });
                }
            }
            return result;
        }
    
        private static int GetColumnCount(Row row)
        {
            int max = -1;
            foreach (var cell in row.Elements<Cell>())
            {
                int idx = GetColumnIndex(cell.CellReference?.Value);
                if (idx > max)
                {
                    max = idx;
                }                
            }
                return max + 1;
        }

        private static int GetColumnIndex(string cellReference)
        {
            if (string.IsNullOrEmpty(cellReference)) return 0;

            int col = 0;
            foreach (char ch in cellReference)
            {
                if (ch < 'A' || ch > 'Z') break;   
                col = col * 26 + (ch - 'A' + 1);
            }
            return col - 1; 
        }

        private static string GetCellValue(Cell cell, SharedStringTable sharedStrings)
        {
            if (cell.CellValue == null) return "";
            string raw = cell.CellValue.InnerText;

            if (cell.DataType != null && cell.DataType.Value == CellValues.SharedString)
            {
                if (sharedStrings != null && int.TryParse(raw, out int idx))
                {
                    var item = sharedStrings.ElementAtOrDefault(idx);
                    return item?.InnerText ?? "";
                }
                return "";
            }
            return raw;
        }

        public static string FindFolderPath(string rootPath, string folderName)
        {
            if (!Directory.Exists(rootPath)) return null;

            try
            {
                string[] found = Directory.GetDirectories(rootPath, folderName, SearchOption.AllDirectories);
                return found.Length > 0 ? found[0] : null;
            }
            catch (UnauthorizedAccessException)
            {
                return null;
            }
        }

        private const string TargetFolderName = "testFolder";

        private static string searchRoot = AppDomain.CurrentDomain.BaseDirectory;


        string path = FindFolderPath(searchRoot, TargetFolderName);

        private void ShowTreeLoad()
        {
            string path = FindFolderPath(searchRoot, TargetFolderName);

            if (path != null)
            {
                FolderPathBox.Text = Path.GetFileNameWithoutExtension(path);
            }
            else
            {
                FolderPathBox.Text = "Папка не найдена";
                MessageBox.Show($"Папка «{TargetFolderName}» не найдена в {searchRoot}");
            }
            string input = FolderPathBox.Text.Trim();

            string folderPath = input;
            if (!Path.IsPathRooted(input))
            {
                folderPath = Path.Combine(AppContext.BaseDirectory, input);
            }

            try
            {
                if (!Directory.Exists(folderPath))
                {
                    throw new DirectoryNotFoundException("Папка не найдена: " + folderPath);
                }

                TreeViewItem root = BuildNode(new DirectoryInfo(folderPath));
                root.IsExpanded = true;
                FolderTreeView.Items.Add(root);
                StatusText.Text = "Дерево построено: " + folderPath;
            }
            catch (Exception ex)
            {
                StatusText.Text = "Ошибка: " + ex.Message;
            }
        }
    }
}
