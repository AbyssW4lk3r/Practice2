using ClosedXML.Excel;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace Practice
{
    public partial class MainWindow : Window
    {
        private bool isMenuExpanded = true;
        private List<string> selectedPdfFiles = new List<string>();

        private DataTable originalData;
        private DataTable analyzedData;
        private List<string> textMasks;

        private Dictionary<(int Length, int HyphenCount), List<string>> _maskIndex;
        private Dictionary<(string Text, string Mask), bool> _matchCache = new Dictionary<(string, string), bool>();

        public MainWindow()
        {
            InitializeComponent();
            ResultsDataGrid.EnableRowVirtualization = true;
            ResultsDataGrid.EnableColumnVirtualization = true;
        }

        private void ToggleMenu_Click(object sender, RoutedEventArgs e)
        {
            isMenuExpanded = !isMenuExpanded;
            TabsPanel.Visibility = isMenuExpanded ? Visibility.Visible : Visibility.Collapsed;
            ToggleMenuButton.Content = isMenuExpanded ? "☰" : "▶";
        }

        private void Tab_Click(object sender, RoutedEventArgs e)
        {
            TabContent1.Visibility = Visibility.Collapsed;
            TabContent2.Visibility = Visibility.Collapsed;
            TabContent3.Visibility = Visibility.Collapsed;

            if (sender == Tab1) TabContent1.Visibility = Visibility.Visible;
            else if (sender == Tab2) TabContent2.Visibility = Visibility.Visible;
            else if (sender == Tab3) TabContent3.Visibility = Visibility.Visible;
        }

        private void Linar_SelectPDF_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dlg = new OpenFileDialog { Filter = "PDF files (*.pdf)|*.pdf", Multiselect = true };
            if (dlg.ShowDialog() == true)
            {
                selectedPdfFiles = dlg.FileNames.ToList();
                MessageBox.Show($"Выбрано {selectedPdfFiles.Count} файлов");
            }
        }

        private async void Linar_Run_Click(object sender, RoutedEventArgs e)
        {
            if (selectedPdfFiles.Count == 0) { MessageBox.Show("Выберите PDF файлы"); return; }

            DataTable table = new DataTable();
            table.Columns.Add("Номер строки");
            table.Columns.Add("Номер страницы");
            table.Columns.Add("Имя файла");
            table.Columns.Add("Текст");

            int lineNum = 1;
            foreach (string file in selectedPdfFiles)
            {
                string name = Path.GetFileNameWithoutExtension(file);
                string text = await Task.Run(() => ExtractTextFromPdf(file));
                string[] lines = text.Split(new[] { '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries);
                int pageNum = 1;
                foreach (string line in lines)
                {
                    if (!string.IsNullOrWhiteSpace(line))
                        table.Rows.Add(lineNum++, pageNum, name, line.Trim());
                }
            }

            string path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), $"PDF_Extracted_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx");
            SaveDataTableToExcel(table, path);
            MessageBox.Show($"Сохранено: {path}\nСтрок: {table.Rows.Count}");
        }

        private string ExtractTextFromPdf(string path) => "Пример текста из PDF файла. Установите пакет PdfPig.\nВторая строка.\nТретья строка с текстом 115-P-003";

        private void Ivan_SelectDWG_Click(object sender, RoutedEventArgs e) => MessageBox.Show("Модуль DWG временно недоступен.");
        private void Ivan_SelectRules_Click(object sender, RoutedEventArgs e) => MessageBox.Show("Модуль DWG временно недоступен.");
        private void Ivan_Run_Click(object sender, RoutedEventArgs e) => MessageBox.Show("Модуль DWG временно недоступен.");

        private void Nikita_SelectExcel_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dlg = new OpenFileDialog { Filter = "Excel files (*.xlsx;*.xls)|*.xlsx;*.xls" };
            if (dlg.ShowDialog() == true)
            {
                ExcelFilePathText.Text = dlg.FileName;
                LoadExcelData(dlg.FileName);
                Nikita_RunAnalysis(null, null);
            }
        }

        private void Nikita_SelectMasksFile_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dlg = new OpenFileDialog { Filter = "Text files (*.txt)|*.txt" };
            if (dlg.ShowDialog() == true)
            {
                MasksFilePathText.Text = dlg.FileName;
                var allMasks = File.ReadAllLines(dlg.FileName).Where(l => !string.IsNullOrWhiteSpace(l)).Select(l => l.Trim()).ToList();

                _maskIndex = new Dictionary<(int, int), List<string>>();
                foreach (var mask in allMasks)
                {
                    int len = mask.Length;
                    int hyp = mask.Count(c => c == '-');
                    var key = (len, hyp);
                    if (!_maskIndex.ContainsKey(key)) _maskIndex[key] = new List<string>();
                    _maskIndex[key].Add(mask);
                }

                foreach (var key in _maskIndex.Keys.ToList())
                    _maskIndex[key] = _maskIndex[key].OrderBy(m => m.Length).ThenBy(m => m.Count(c => c == 'X')).ToList();

                textMasks = allMasks;
                MessageBox.Show($"Загружено масок: {textMasks.Count}");
                if (originalData != null) Nikita_RunAnalysis(null, null);
            }
        }

        private async void Nikita_RunAnalysis(object sender, RoutedEventArgs e)
        {
            if (originalData == null || originalData.Rows.Count == 0) return;

            Mouse.OverrideCursor = Cursors.Wait;
            FilterByMask.IsEnabled = false;

            try
            {
                bool filterEnabled = FilterByMask.IsChecked == true;
                bool spaces = FilterBySpaces.IsChecked == true;
                bool russian = FilterByRussianChars.IsChecked == true;
                bool newlines = FilterByNewlines.IsChecked == true;
                bool hideHyphenOnly = HideHyphenOnly?.IsChecked == true; 

                var result = await Task.Run(() => FilterDataAsync(originalData, filterEnabled, spaces, russian, newlines, hideHyphenOnly));

                analyzedData = result.Data;
                ResultsDataGrid.ItemsSource = analyzedData.DefaultView;
                UpdateStats();
            }
            finally
            {
                Mouse.OverrideCursor = null;
                FilterByMask.IsEnabled = true;
            }
        }

        private (DataTable Data, List<string> CriteriaList) FilterDataAsync(DataTable data, bool filterEnabled, bool checkSpaces, bool checkRussian, bool checkNewlines, bool hideHyphenOnly)
        {
            DataTable result = data.Clone();
            result.Columns.Add("Критерий", typeof(string));
            if (checkSpaces) result.Columns.Add("Пробелы (в начале или конце)");
            if (checkRussian) result.Columns.Add("Русские символы");
            if (checkNewlines) result.Columns.Add("Разрывы строк");

            var criteriaList = new List<string>();

            for (int i = 0; i < data.Rows.Count; i++)
            {
                string text = data.Rows[i][0]?.ToString() ?? "";

                bool passed = false;
                string criteria = "не прошла";

                if (!filterEnabled)
                {
                    passed = true;
                    criteria = "фильтр выключен";
                }
                else
                {
                    string matchCriteria = GetMatchCriteria(text);
                    if (matchCriteria != "не прошла")
                    {
                        if (hideHyphenOnly && matchCriteria == "по дефисам")
                        {
                            passed = false;
                            criteria = "не прошла";
                        }
                        else
                        {
                            passed = true;
                            criteria = matchCriteria;
                        }
                    }
                }

                if (passed)
                {
                    DataRow newRow = result.NewRow();
                    foreach (DataColumn col in data.Columns)
                        newRow[col.ColumnName] = data.Rows[i][col.ColumnName];

                    newRow["Критерий"] = criteria;

                    if (checkSpaces)
                        newRow["Пробелы (в начале или конце)"] = (text.StartsWith(" ") || text.EndsWith(" ")) ? "Есть" : "Нет";
                    if (checkRussian)
                        newRow["Русские символы"] = Regex.IsMatch(text, @"[а-яёА-ЯЁ]") ? "Есть" : "Нет";
                    if (checkNewlines)
                        newRow["Разрывы строк"] = (text.Contains("\n") || text.Contains("\r")) ? "Есть" : "Нет";

                    result.Rows.Add(newRow);
                    criteriaList.Add(criteria);
                }
            }

            return (result, criteriaList);
        }

        private void Nikita_ExportToExcel_Click(object sender, RoutedEventArgs e)
        {
            DataTable dataToExport = analyzedData ?? originalData;
            if (dataToExport == null || dataToExport.Rows.Count == 0)
            {
                MessageBox.Show("Нет данных для экспорта");
                return;
            }

            SaveFileDialog dlg = new SaveFileDialog { Filter = "Excel files (*.xlsx)|*.xlsx", FileName = $"Filtered_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx" };
            if (dlg.ShowDialog() == true)
            {
                SaveDataTableToExcel(dataToExport, dlg.FileName);
                MessageBox.Show($"Сохранено: {dlg.FileName}");
            }
        }

        private string GetMatchCriteria(string text)
        {
            if (string.IsNullOrEmpty(text)) return "не прошла";

            int len = text.Length;
            int hyp = text.Count(c => c == '-');
            var key = (len, hyp);

            if (_maskIndex != null && _maskIndex.ContainsKey(key))
            {
                foreach (string mask in _maskIndex[key])
                    if (IsMatchMaskFast(text, mask)) return "по маске";
            }

            if (hyp == 1 && _maskIndex != null)
            {
                foreach (var kv in _maskIndex)
                    if (kv.Key.HyphenCount == 1)
                        foreach (string mask in kv.Value)
                            if (IsMatchMaskFast(text, mask)) return "по маске";
            }

            if (hyp >= 2 && !HasRussianLetters(text))
                return "по дефисам";

            return "не прошла";
        }

        private bool HasRussianLetters(string text)
        {
            foreach (char c in text)
                if (c >= 'А' && c <= 'я' || c == 'ё' || c == 'Ё')
                    return true;
            return false;
        }

        private bool IsMatchMaskFast(string text, string mask)
        {
            var key = (text, mask);
            if (_matchCache.TryGetValue(key, out bool cached)) return cached;

            if (text.Length != mask.Length)
            {
                _matchCache[key] = false;
                return false;
            }

            for (int i = 0; i < text.Length; i++)
            {
                char tc = text[i];
                char mc = mask[i];

                if (mc == 'X' && !char.IsDigit(tc)) { _matchCache[key] = false; return false; }
                if (mc == 'A' && !(tc >= 'A' && tc <= 'Z')) { _matchCache[key] = false; return false; }
                if (mc == 'Z' && !(char.IsDigit(tc) || (tc >= 'A' && tc <= 'Z'))) { _matchCache[key] = false; return false; }
                if (mc != tc && mc != 'X' && mc != 'A' && mc != 'Z') { _matchCache[key] = false; return false; }
            }

            _matchCache[key] = true;
            return true;
        }

        private void UpdateStats()
        {
            int total = originalData?.Rows.Count ?? 0;
            int filtered = analyzedData?.Rows.Count ?? 0;
            StatsText.Text = $"Всего строк: {total} | После фильтра: {filtered}";
        }

        private void LoadExcelData(string filePath)
        {
            using (var workbook = new XLWorkbook(filePath))
            {
                var worksheet = workbook.Worksheet(1);
                var dt = new DataTable();

                var rows = worksheet.RowsUsed().ToList();
                if (rows.Count == 0) return;

                int maxCols = 0;
                foreach (var row in rows)
                    maxCols = Math.Max(maxCols, row.Cells().Count());

                for (int i = 0; i < maxCols; i++)
                    dt.Columns.Add($"Column{i + 1}");

                foreach (var row in rows)
                {
                    var newRow = dt.NewRow();
                    var cells = row.Cells().ToList();
                    for (int i = 0; i < cells.Count && i < maxCols; i++)
                        newRow[i] = cells[i].GetString();
                    dt.Rows.Add(newRow);
                }

                originalData = dt;
                ResultsDataGrid.ItemsSource = originalData.DefaultView;
            }
        }

        private void SaveDataTableToExcel(DataTable data, string path)
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("Анализ");
                for (int i = 0; i < data.Columns.Count; i++)
                    ws.Cell(1, i + 1).Value = data.Columns[i].ColumnName;
                for (int i = 0; i < data.Rows.Count; i++)
                    for (int j = 0; j < data.Columns.Count; j++)
                        ws.Cell(i + 2, j + 1).Value = data.Rows[i][j]?.ToString() ?? "";
                ws.Columns().AdjustToContents();
                wb.SaveAs(path);
            }
        }
    }
}