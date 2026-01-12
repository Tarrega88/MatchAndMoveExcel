using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Microsoft.Win32;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System.Drawing;

namespace MatchAndMoveExcel
{
    public partial class MainWindow : Window
    {
        private string? _file1Path;
        private string? _file2Path;
        private ExcelPackage? _package1;
        private ExcelPackage? _package2;
        private readonly List<DiscrepancyCheckRow> _discrepancyChecks = new();
        private readonly List<IgnoreWordRow> _ignoreWords = new();

        public MainWindow()
        {
            InitializeComponent();
            // EPPlus license context for non-commercial use
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        }

        #region Browse Buttons

        private void BrowseFile1_Click(object sender, RoutedEventArgs e)
        {
            var openFileDialog = new OpenFileDialog
            {
                Filter = "Excel Files (*.xlsx)|*.xlsx",
                Title = "Select Excel File 1 (Source)"
            };

            if (openFileDialog.ShowDialog() == true)
            {
                LoadFile1(openFileDialog.FileName);
            }
        }

        private void BrowseFile2_Click(object sender, RoutedEventArgs e)
        {
            var openFileDialog = new OpenFileDialog
            {
                Filter = "Excel Files (*.xlsx)|*.xlsx",
                Title = "Select Excel File 2 (Data to Move)"
            };

            if (openFileDialog.ShowDialog() == true)
            {
                LoadFile2(openFileDialog.FileName);
            }
        }

        #endregion

        #region Load Excel Files

        private void LoadFile1(string filePath)
        {
            try
            {
                _file1Path = filePath;
                File1PathText.Text = filePath;

                // Dispose previous package if any
                _package1?.Dispose();
                _package1 = new ExcelPackage(new FileInfo(filePath));

                // Populate sheet combo box
                Sheet1Combo.Items.Clear();

                foreach (var sheet in _package1.Workbook.Worksheets)
                {
                    Sheet1Combo.Items.Add(sheet.Name);
                }

                if (Sheet1Combo.Items.Count > 0)
                {
                    Sheet1Combo.SelectedIndex = 0;
                }

                UpdateStatus();
                UpdateAllDiscrepancyCheckCombos();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading File 1: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                StatusText.Text = "Error loading File 1.";
            }
        }

        private void LoadFile2(string filePath)
        {
            try
            {
                _file2Path = filePath;
                File2PathText.Text = filePath;

                // Dispose previous package if any
                _package2?.Dispose();
                _package2 = new ExcelPackage(new FileInfo(filePath));

                // Populate sheet combo box
                Sheet2Combo.Items.Clear();

                foreach (var sheet in _package2.Workbook.Worksheets)
                {
                    Sheet2Combo.Items.Add(sheet.Name);
                }

                if (Sheet2Combo.Items.Count > 0)
                {
                    Sheet2Combo.SelectedIndex = 0;
                }

                UpdateStatus();
                UpdateAllDiscrepancyCheckCombos();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading File 2: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                StatusText.Text = "Error loading File 2.";
            }
        }

        private void UpdateStatus()
        {
            string file1Status = string.IsNullOrEmpty(_file1Path) ? "not loaded" : Path.GetFileName(_file1Path);
            string file2Status = string.IsNullOrEmpty(_file2Path) ? "not loaded" : Path.GetFileName(_file2Path);
            StatusText.Text = $"File 1: {file1Status} | File 2: {file2Status}";
        }

        #endregion

        #region Sheet Selection Changed - Populate Column Combos

        private void Sheet1Combo_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            RefreshFile1ColumnCombo();
            UpdateAllDiscrepancyCheckCombos();
        }

        private void Sheet2Combo_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            RefreshFile2ColumnCombo();
            UpdateAllDiscrepancyCheckCombos();
        }

        private void Sheet1StartRowBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            RefreshFile1ColumnCombo();
            UpdateAllDiscrepancyCheckCombos();
        }

        private void Sheet2StartRowBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            RefreshFile2ColumnCombo();
            UpdateAllDiscrepancyCheckCombos();
        }

        private void Sheet1ColumnCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            UpdateFile1Preview();
        }

        private void Sheet2ColumnCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            UpdateFile2Preview();
        }

        private void RefreshFile1ColumnCombo()
        {
            int startRow = 1;
            if (int.TryParse(Sheet1StartRowBox.Text, out int parsed) && parsed >= 1)
                startRow = parsed;
            PopulateColumnCombo(_package1, Sheet1Combo, Sheet1ColumnCombo, startRow);
            UpdateFile1Preview();
        }

        private void RefreshFile2ColumnCombo()
        {
            int startRow = 1;
            if (int.TryParse(Sheet2StartRowBox.Text, out int parsed) && parsed >= 1)
                startRow = parsed;
            PopulateColumnCombo(_package2, Sheet2Combo, Sheet2ColumnCombo, startRow);
            UpdateFile2Preview();
        }

        private void PopulateColumnCombo(ExcelPackage? package, ComboBox sheetCombo, ComboBox columnCombo, int previewRow = 1)
        {
            // Save current selection
            string? currentSelection = columnCombo.SelectedItem?.ToString();
            string? currentColumnLetter = currentSelection != null ? ExtractColumnLetter(currentSelection) : null;

            columnCombo.Items.Clear();

            if (package == null || sheetCombo.SelectedItem == null)
                return;

            string sheetName = sheetCombo.SelectedItem.ToString()!;
            var sheet = package.Workbook.Worksheets[sheetName];

            if (sheet?.Dimension == null)
                return;

            int lastCol = sheet.Dimension.End.Column;

            // Add column letters with preview of first value
            int? restoreIndex = null;
            for (int col = 1; col <= lastCol; col++)
            {
                string colLetter = GetColumnLetter(col);
                string preview = GetCellPreview(sheet, previewRow, col);
                string displayText = string.IsNullOrEmpty(preview) 
                    ? colLetter 
                    : $"{colLetter} - {preview}";
                
                columnCombo.Items.Add(displayText);
                
                if (colLetter == currentColumnLetter)
                    restoreIndex = col - 1;
            }

            if (restoreIndex.HasValue)
                columnCombo.SelectedIndex = restoreIndex.Value;
            else if (columnCombo.Items.Count > 0)
                columnCombo.SelectedIndex = 0;
        }

        private static string GetCellPreview(ExcelWorksheet sheet, int row, int col)
        {
            var cellValue = sheet.Cells[row, col].Value;
            if (cellValue == null)
                return "";
            
            string text = cellValue.ToString() ?? "";
            // Truncate long values
            if (text.Length > 25)
                text = text.Substring(0, 22) + "...";
            return text;
        }

        /// <summary>
        /// Extracts the column letter from a display string like "A - John Smith" or just "A"
        /// </summary>
        private static string ExtractColumnLetter(string displayText)
        {
            if (string.IsNullOrEmpty(displayText))
                return "";
            
            int dashIndex = displayText.IndexOf(" - ");
            if (dashIndex > 0)
                return displayText.Substring(0, dashIndex);
            
            return displayText;
        }

        private static string GetColumnLetter(int columnNumber)
        {
            string result = "";
            while (columnNumber > 0)
            {
                columnNumber--;
                result = (char)('A' + columnNumber % 26) + result;
                columnNumber /= 26;
            }
            return result;
        }

        private static int GetColumnNumber(string columnLetter)
        {
            int result = 0;
            foreach (char c in columnLetter.ToUpperInvariant())
            {
                result = result * 26 + (c - 'A' + 1);
            }
            return result;
        }

        #endregion

        #region Cell Preview

        private void UpdateFile1Preview()
        {
            if (File1PreviewList == null) return;
            
            var columnPreviews = new List<ColumnPreviewData>();
            
            if (_package1 != null && Sheet1Combo.SelectedItem != null)
            {
                string sheetName = Sheet1Combo.SelectedItem.ToString()!;
                var sheet = _package1.Workbook.Worksheets[sheetName];
                
                if (sheet?.Dimension != null)
                {
                    string? selectedColLetter = Sheet1ColumnCombo.SelectedItem != null 
                        ? ExtractColumnLetter(Sheet1ColumnCombo.SelectedItem.ToString()!) 
                        : null;
                    
                    for (int col = 1; col <= sheet.Dimension.End.Column; col++)
                    {
                        string colLetter = GetColumnLetter(col);
                        var values = GetFirstNonEmptyValues(sheet, col, 1, 10);
                        
                        bool isSelected = colLetter == selectedColLetter;
                        
                        columnPreviews.Add(new ColumnPreviewData
                        {
                            ColumnHeader = $"Column {colLetter}" + (values.Count > 0 ? $" ({values.Count} values)" : " (empty)"),
                            Values = values,
                            IsSelected = isSelected,
                            Background = isSelected ? new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(200, 230, 255)) 
                                                   : new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(245, 245, 245)),
                            HeaderForeground = isSelected ? new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0, 80, 160))
                                                         : new System.Windows.Media.SolidColorBrush(System.Windows.Media.Colors.Black)
                        });
                    }
                }
            }
            
            File1PreviewList.ItemsSource = columnPreviews;
        }

        private void UpdateFile2Preview()
        {
            if (File2PreviewList == null) return;
            
            var columnPreviews = new List<ColumnPreviewData>();
            
            if (_package2 != null && Sheet2Combo.SelectedItem != null)
            {
                string sheetName = Sheet2Combo.SelectedItem.ToString()!;
                var sheet = _package2.Workbook.Worksheets[sheetName];
                
                if (sheet?.Dimension != null)
                {
                    string? selectedColLetter = Sheet2ColumnCombo.SelectedItem != null 
                        ? ExtractColumnLetter(Sheet2ColumnCombo.SelectedItem.ToString()!) 
                        : null;
                    
                    for (int col = 1; col <= sheet.Dimension.End.Column; col++)
                    {
                        string colLetter = GetColumnLetter(col);
                        var values = GetFirstNonEmptyValues(sheet, col, 1, 10);
                        
                        bool isSelected = colLetter == selectedColLetter;
                        
                        columnPreviews.Add(new ColumnPreviewData
                        {
                            ColumnHeader = $"Column {colLetter}" + (values.Count > 0 ? $" ({values.Count} values)" : " (empty)"),
                            Values = values,
                            IsSelected = isSelected,
                            Background = isSelected ? new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(200, 230, 255)) 
                                                   : new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(245, 245, 245)),
                            HeaderForeground = isSelected ? new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0, 80, 160))
                                                         : new System.Windows.Media.SolidColorBrush(System.Windows.Media.Colors.Black)
                        });
                    }
                }
            }
            
            File2PreviewList.ItemsSource = columnPreviews;
        }

        private static List<string> GetFirstNonEmptyValues(ExcelWorksheet sheet, int col, int startRow, int maxCount)
        {
            var values = new List<string>();
            int lastRow = sheet.Dimension?.End.Row ?? 0;
            
            for (int row = startRow; row <= lastRow && values.Count < maxCount; row++)
            {
                var cellValue = sheet.Cells[row, col].Value;
                if (cellValue != null)
                {
                    string text = cellValue.ToString() ?? "";
                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        // Truncate long values for display
                        if (text.Length > 40)
                            text = text.Substring(0, 37) + "...";
                        values.Add(text);
                    }
                }
            }
            
            return values;
        }

        #endregion

        #region Ignore Words Management

        private void AddIgnoreWord_Click(object sender, RoutedEventArgs e)
        {
            var wordRow = new IgnoreWordRow();
            _ignoreWords.Add(wordRow);

            // Create the UI row
            var rowPanel = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 2, 0, 2) };
            wordRow.Panel = rowPanel;

            // Word input
            wordRow.WordBox = new TextBox { Width = 150, ToolTip = "Enter word to ignore (case-insensitive exact match)" };
            rowPanel.Children.Add(wordRow.WordBox);

            // Remove button
            var removeButton = new Button { Content = "Remove", Margin = new Thickness(8, 0, 0, 0), Padding = new Thickness(8, 2, 8, 2) };
            removeButton.Click += (s, args) => RemoveIgnoreWord(wordRow);
            rowPanel.Children.Add(removeButton);

            IgnoreWordsPanel.Children.Add(rowPanel);
        }

        private void RemoveIgnoreWord(IgnoreWordRow wordRow)
        {
            _ignoreWords.Remove(wordRow);
            if (wordRow.Panel != null)
            {
                IgnoreWordsPanel.Children.Remove(wordRow.Panel);
            }
        }

        private List<string> GetIgnoreWordsList()
        {
            var words = new List<string>();
            foreach (var wordRow in _ignoreWords)
            {
                string word = wordRow.WordBox?.Text?.Trim() ?? "";
                if (!string.IsNullOrEmpty(word))
                {
                    words.Add(word);
                }
            }
            return words;
        }

        private static List<string> ParseIgnoreWords(string input)
        {
            var words = new List<string>();
            if (string.IsNullOrWhiteSpace(input))
                return words;

            foreach (string word in input.Split(','))
            {
                string trimmed = word.Trim();
                if (!string.IsNullOrEmpty(trimmed))
                {
                    words.Add(trimmed);
                }
            }
            return words;
        }

        private static List<string> GetIgnoreWordsFromCheck(DiscrepancyCheckRow check)
        {
            var words = new List<string>();
            foreach (var wordBox in check.IgnoreWordBoxes)
            {
                string word = wordBox.Text?.Trim() ?? "";
                if (!string.IsNullOrEmpty(word))
                {
                    words.Add(word);
                }
            }
            return words;
        }

        #endregion

        #region Discrepancy Check Management

        private void AddDiscrepancyCheck_Click(object sender, RoutedEventArgs e)
        {
            var checkRow = new DiscrepancyCheckRow();
            _discrepancyChecks.Add(checkRow);

            // Create the main container (vertical stack)
            var containerPanel = new StackPanel { Orientation = Orientation.Vertical, Margin = new Thickness(0, 4, 0, 8) };
            containerPanel.Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(250, 250, 250));
            var border = new System.Windows.Controls.Border 
            { 
                BorderBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(220, 220, 220)),
                BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(4),
                Padding = new Thickness(8),
                Child = containerPanel
            };
            checkRow.Panel = containerPanel;
            checkRow.Border = border;

            // First row: columns and ignore chars
            var rowPanel = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 0, 4) };

            // File 1 column
            rowPanel.Children.Add(new TextBlock { Text = "File 1 Column:", VerticalAlignment = VerticalAlignment.Center });
            checkRow.File1ColumnCombo = new ComboBox { Width = 180, Margin = new Thickness(8, 0, 0, 0) };
            rowPanel.Children.Add(checkRow.File1ColumnCombo);

            // "vs" label
            rowPanel.Children.Add(new TextBlock { Text = "vs", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(12, 0, 12, 0) });

            // File 2 column
            rowPanel.Children.Add(new TextBlock { Text = "File 2 Column:", VerticalAlignment = VerticalAlignment.Center });
            checkRow.File2ColumnCombo = new ComboBox { Width = 180, Margin = new Thickness(8, 0, 0, 0) };
            rowPanel.Children.Add(checkRow.File2ColumnCombo);

            // Ignore characters
            rowPanel.Children.Add(new TextBlock { Text = "Ignore Chars:", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(12, 0, 0, 0) });
            checkRow.IgnoreCharsBox = new TextBox { Width = 50, Margin = new Thickness(8, 0, 0, 0), ToolTip = "Characters to ignore when comparing" };
            rowPanel.Children.Add(checkRow.IgnoreCharsBox);

            // Remove check button
            var removeButton = new Button { Content = "Remove Check", Margin = new Thickness(16, 0, 0, 0), Padding = new Thickness(8, 2, 8, 2) };
            removeButton.Click += (s, args) => RemoveDiscrepancyCheck(checkRow);
            rowPanel.Children.Add(removeButton);

            containerPanel.Children.Add(rowPanel);

            // Second row: ignore words section
            var ignoreWordsRow = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 4, 0, 0) };
            ignoreWordsRow.Children.Add(new TextBlock { Text = "Ignore Words:", VerticalAlignment = VerticalAlignment.Center, Width = 80 });
            
            // Container for ignore word entries
            checkRow.IgnoreWordsPanel = new StackPanel { Orientation = Orientation.Horizontal };
            ignoreWordsRow.Children.Add(checkRow.IgnoreWordsPanel);

            // Add ignore word button
            var addWordButton = new Button { Content = "+", Width = 24, Height = 24, Margin = new Thickness(4, 0, 0, 0), ToolTip = "Add ignore word", Padding = new Thickness(0) };
            addWordButton.Click += (s, args) => AddIgnoreWordToCheck(checkRow);
            ignoreWordsRow.Children.Add(addWordButton);

            containerPanel.Children.Add(ignoreWordsRow);

            DiscrepancyChecksPanel.Children.Add(border);

            // Populate the combos
            PopulateDiscrepancyCheckCombos(checkRow);
        }

        private void AddIgnoreWordToCheck(DiscrepancyCheckRow checkRow)
        {
            if (checkRow.IgnoreWordsPanel == null) return;

            var wordEntry = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 0, 4, 0) };
            var wordBox = new TextBox { Width = 80, ToolTip = "Word to ignore (case-insensitive)" };
            var removeBtn = new Button { Content = "×", Width = 20, Height = 20, Margin = new Thickness(2, 0, 0, 0), Padding = new Thickness(0), ToolTip = "Remove this word" };
            
            removeBtn.Click += (s, args) => {
                checkRow.IgnoreWordsPanel.Children.Remove(wordEntry);
                checkRow.IgnoreWordBoxes.Remove(wordBox);
            };

            wordEntry.Children.Add(wordBox);
            wordEntry.Children.Add(removeBtn);
            
            checkRow.IgnoreWordsPanel.Children.Add(wordEntry);
            checkRow.IgnoreWordBoxes.Add(wordBox);
        }

        private void RemoveDiscrepancyCheck(DiscrepancyCheckRow checkRow)
        {
            _discrepancyChecks.Remove(checkRow);
            if (checkRow.Border != null)
            {
                DiscrepancyChecksPanel.Children.Remove(checkRow.Border);
            }
        }

        private void UpdateAllDiscrepancyCheckCombos()
        {
            foreach (var checkRow in _discrepancyChecks)
            {
                PopulateDiscrepancyCheckCombos(checkRow);
            }
        }

        private void PopulateDiscrepancyCheckCombos(DiscrepancyCheckRow checkRow)
        {
            if (checkRow.File1ColumnCombo == null || checkRow.File2ColumnCombo == null)
                return;

            // Save current selections (extract column letter from preview format)
            string? file1Selection = checkRow.File1ColumnCombo.SelectedItem?.ToString();
            string? file1ColLetter = file1Selection != null ? ExtractColumnLetter(file1Selection) : null;
            string? file2Selection = checkRow.File2ColumnCombo.SelectedItem?.ToString();
            string? file2ColLetter = file2Selection != null ? ExtractColumnLetter(file2Selection) : null;

            // Get preview row for File 1
            int file1PreviewRow = 1;
            if (int.TryParse(Sheet1StartRowBox.Text, out int parsed1) && parsed1 >= 1)
                file1PreviewRow = parsed1;

            // Get preview row for File 2
            int file2PreviewRow = 1;
            if (int.TryParse(Sheet2StartRowBox.Text, out int parsed2) && parsed2 >= 1)
                file2PreviewRow = parsed2;

            // Populate File 1 column combo
            checkRow.File1ColumnCombo.Items.Clear();
            int? restoreIndex1 = null;
            if (_package1 != null && Sheet1Combo.SelectedItem != null)
            {
                string sheetName = Sheet1Combo.SelectedItem.ToString()!;
                var sheet = _package1.Workbook.Worksheets[sheetName];
                if (sheet?.Dimension != null)
                {
                    for (int col = 1; col <= sheet.Dimension.End.Column; col++)
                    {
                        string colLetter = GetColumnLetter(col);
                        string preview = GetCellPreview(sheet, file1PreviewRow, col);
                        string displayText = string.IsNullOrEmpty(preview) 
                            ? colLetter 
                            : $"{colLetter} - {preview}";
                        checkRow.File1ColumnCombo.Items.Add(displayText);
                        
                        if (colLetter == file1ColLetter)
                            restoreIndex1 = col - 1;
                    }
                }
            }

            // Populate File 2 column combo
            checkRow.File2ColumnCombo.Items.Clear();
            int? restoreIndex2 = null;
            if (_package2 != null && Sheet2Combo.SelectedItem != null)
            {
                string sheetName = Sheet2Combo.SelectedItem.ToString()!;
                var sheet = _package2.Workbook.Worksheets[sheetName];
                if (sheet?.Dimension != null)
                {
                    for (int col = 1; col <= sheet.Dimension.End.Column; col++)
                    {
                        string colLetter = GetColumnLetter(col);
                        string preview = GetCellPreview(sheet, file2PreviewRow, col);
                        string displayText = string.IsNullOrEmpty(preview) 
                            ? colLetter 
                            : $"{colLetter} - {preview}";
                        checkRow.File2ColumnCombo.Items.Add(displayText);
                        
                        if (colLetter == file2ColLetter)
                            restoreIndex2 = col - 1;
                    }
                }
            }

            // Restore selections if possible
            if (restoreIndex1.HasValue)
                checkRow.File1ColumnCombo.SelectedIndex = restoreIndex1.Value;
            else if (checkRow.File1ColumnCombo.Items.Count > 0)
                checkRow.File1ColumnCombo.SelectedIndex = 0;

            if (restoreIndex2.HasValue)
                checkRow.File2ColumnCombo.SelectedIndex = restoreIndex2.Value;
            else if (checkRow.File2ColumnCombo.Items.Count > 0)
                checkRow.File2ColumnCombo.SelectedIndex = 0;
        }

        #endregion

        #region Process Button

        private void ProcessButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(_file1Path) || !File.Exists(_file1Path))
            {
                MessageBox.Show("Please select File 1 (source) first.", "No File", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (string.IsNullOrEmpty(_file2Path) || !File.Exists(_file2Path))
            {
                MessageBox.Show("Please select File 2 (data to move) first.", "No File", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (Sheet1Combo.SelectedItem == null || Sheet2Combo.SelectedItem == null)
            {
                MessageBox.Show("Please select worksheets for both files.", "Missing Selection", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (Sheet1ColumnCombo.SelectedItem == null || Sheet2ColumnCombo.SelectedItem == null)
            {
                MessageBox.Show("Please select comparison columns for both files.", "Missing Selection", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (!int.TryParse(Sheet1StartRowBox.Text, out int sheet1StartRow) || sheet1StartRow < 1)
            {
                MessageBox.Show("Please enter a valid start row for File 1.", "Invalid Start Row", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (!int.TryParse(Sheet2StartRowBox.Text, out int sheet2StartRow) || sheet2StartRow < 1)
            {
                MessageBox.Show("Please enter a valid start row for File 2.", "Invalid Start Row", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // Validate discrepancy checks
            var discrepancyCheckConfigs = new List<DiscrepancyCheckConfig>();
            foreach (var check in _discrepancyChecks)
            {
                if (check.File1ColumnCombo?.SelectedItem == null || check.File2ColumnCombo?.SelectedItem == null)
                {
                    MessageBox.Show("Please select columns for all discrepancy checks, or remove incomplete ones.", "Missing Selection", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                discrepancyCheckConfigs.Add(new DiscrepancyCheckConfig
                {
                    File1Column = ExtractColumnLetter(check.File1ColumnCombo.SelectedItem.ToString()!),
                    File2Column = ExtractColumnLetter(check.File2ColumnCombo.SelectedItem.ToString()!),
                    IgnoreChars = check.IgnoreCharsBox?.Text ?? "",
                    IgnoreWords = GetIgnoreWordsFromCheck(check)
                });
            }

            try
            {
                Mouse.OverrideCursor = Cursors.Wait;
                StatusText.Text = "Processing...";

                string sheet1Name = Sheet1Combo.SelectedItem.ToString()!;
                string sheet2Name = Sheet2Combo.SelectedItem.ToString()!;
                string sheet1Column = ExtractColumnLetter(Sheet1ColumnCombo.SelectedItem.ToString()!);
                string sheet2Column = ExtractColumnLetter(Sheet2ColumnCombo.SelectedItem.ToString()!);
                string ignoreChars = IgnoreCharsBox.Text ?? "";
                List<string> ignoreWords = GetIgnoreWordsList();

                ProcessExcel(_file1Path, sheet1Name, sheet1Column, sheet1StartRow,
                            _file2Path, sheet2Name, sheet2Column, sheet2StartRow, 
                            ignoreChars, ignoreWords, discrepancyCheckConfigs);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error processing files: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                StatusText.Text = "Error processing files.";
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }
        }

        #endregion

        #region Excel Processing Logic

        private void ProcessExcel(string file1Path, string sheet1Name, string sheet1Column, int sheet1StartRow,
                                  string file2Path, string sheet2Name, string sheet2Column, int sheet2StartRow,
                                  string ignoreChars, List<string> ignoreWords, List<DiscrepancyCheckConfig> discrepancyChecks)
        {
            // Load both files fresh for processing
            using var package1 = new ExcelPackage(new FileInfo(file1Path));
            using var package2 = new ExcelPackage(new FileInfo(file2Path));

            var sheet1 = package1.Workbook.Worksheets[sheet1Name];
            var sheet2 = package2.Workbook.Worksheets[sheet2Name];

            if (sheet1 == null)
            {
                MessageBox.Show($"Worksheet '{sheet1Name}' not found in File 1.", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            if (sheet2 == null)
            {
                MessageBox.Show($"Worksheet '{sheet2Name}' not found in File 2.", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            int sheet1ColNum = GetColumnNumber(sheet1Column);
            int sheet2ColNum = GetColumnNumber(sheet2Column);

            int sheet1LastRow = sheet1.Dimension?.End.Row ?? 0;
            int sheet1LastCol = sheet1.Dimension?.End.Column ?? 0;
            int sheet2LastRow = sheet2.Dimension?.End.Row ?? 0;
            int sheet2LastCol = sheet2.Dimension?.End.Column ?? 0;

            if (sheet1LastRow < sheet1StartRow)
            {
                MessageBox.Show("No data found in File 1 starting from the specified row.", "No Data", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            if (sheet2LastRow < sheet2StartRow)
            {
                MessageBox.Show("No data found in File 2 starting from the specified row.", "No Data", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            // Build a lookup from File 2: normalized key -> row data
            var file2Data = new Dictionary<string, File2RowData>();

            for (int row = sheet2StartRow; row <= sheet2LastRow; row++)
            {
                string cellValue = GetCellText(sheet2, row, sheet2ColNum);
                if (string.IsNullOrWhiteSpace(cellValue)) continue;

                string normalizedKey = NormalizeForComparison(cellValue, ignoreChars, ignoreWords);
                
                // Only store the first occurrence if there are duplicates
                if (!file2Data.ContainsKey(normalizedKey))
                {
                    file2Data[normalizedKey] = new File2RowData
                    {
                        OriginalRow = row,
                        RowValues = ExtractRowRange(sheet2, row, 1, sheet2LastCol)
                    };
                }
            }

            // Create output workbook with a copy of File 1's sheet
            using var outputPackage = new ExcelPackage();
            var outputSheet = outputPackage.Workbook.Worksheets.Add(sheet1Name);

            // Find the first empty column in File 1 (where we'll append File 2 data)
            int appendStartCol = sheet1LastCol + 1;

            int matchCount = 0;
            int discrepancyCount = 0;

            // Copy all File 1 data and merge matches
            // First, copy header rows (before start row)
            for (int row = 1; row < sheet1StartRow; row++)
            {
                for (int col = 1; col <= sheet1LastCol; col++)
                {
                    outputSheet.Cells[row, col].Value = sheet1.Cells[row, col].Value;
                }
                // Also copy File 2 headers if we have header row
                if (row == 1 && sheet2StartRow > 1)
                {
                    for (int col = 1; col <= sheet2LastCol; col++)
                    {
                        outputSheet.Cells[row, appendStartCol + col - 1].Value = sheet2.Cells[1, col].Value;
                    }
                }
            }

            // Process data rows
            for (int row = sheet1StartRow; row <= sheet1LastRow; row++)
            {
                // Copy File 1 row data
                for (int col = 1; col <= sheet1LastCol; col++)
                {
                    outputSheet.Cells[row, col].Value = sheet1.Cells[row, col].Value;
                }

                // Check for match
                string file1CellValue = GetCellText(sheet1, row, sheet1ColNum);
                if (!string.IsNullOrWhiteSpace(file1CellValue))
                {
                    string normalizedKey = NormalizeForComparison(file1CellValue, ignoreChars, ignoreWords);

                    if (file2Data.TryGetValue(normalizedKey, out var file2Row))
                    {
                        // Found a match! Append File 2 data to this row
                        for (int i = 0; i < file2Row.RowValues.Length; i++)
                        {
                            outputSheet.Cells[row, appendStartCol + i].Value = file2Row.RowValues[i];
                        }

                        // Check for discrepancies
                        foreach (var check in discrepancyChecks)
                        {
                            int file1CheckCol = GetColumnNumber(check.File1Column);
                            int file2CheckCol = GetColumnNumber(check.File2Column);

                            string file1Val = GetCellText(sheet1, row, file1CheckCol);
                            string file2Val = file2Row.RowValues[file2CheckCol - 1]?.ToString() ?? "";

                            // Apply ignore characters for this check
                            string normalizedFile1Val = file1Val.Trim();
                            string normalizedFile2Val = file2Val.Trim();
                            foreach (char c in check.IgnoreChars)
                            {
                                normalizedFile1Val = normalizedFile1Val.Replace(c.ToString(), "");
                                normalizedFile2Val = normalizedFile2Val.Replace(c.ToString(), "");
                            }

                            // Apply ignore words for this check (case-insensitive)
                            foreach (string word in check.IgnoreWords)
                            {
                                if (!string.IsNullOrEmpty(word))
                                {
                                    normalizedFile1Val = System.Text.RegularExpressions.Regex.Replace(
                                        normalizedFile1Val,
                                        System.Text.RegularExpressions.Regex.Escape(word),
                                        "",
                                        System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                                    normalizedFile2Val = System.Text.RegularExpressions.Regex.Replace(
                                        normalizedFile2Val,
                                        System.Text.RegularExpressions.Regex.Escape(word),
                                        "",
                                        System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                                }
                            }

                            // Compare values (case-insensitive)
                            if (!string.Equals(normalizedFile1Val, normalizedFile2Val, StringComparison.OrdinalIgnoreCase))
                            {
                                // Highlight both cells in yellow
                                outputSheet.Cells[row, file1CheckCol].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                outputSheet.Cells[row, file1CheckCol].Style.Fill.BackgroundColor.SetColor(Color.Yellow);

                                int outputFile2Col = appendStartCol + file2CheckCol - 1;
                                outputSheet.Cells[row, outputFile2Col].Style.Fill.PatternType = ExcelFillStyle.Solid;
                                outputSheet.Cells[row, outputFile2Col].Style.Fill.BackgroundColor.SetColor(Color.Yellow);

                                discrepancyCount++;
                            }
                        }

                        matchCount++;

                        // Remove from dictionary to prevent duplicate matches
                        file2Data.Remove(normalizedKey);
                    }
                }
            }

            // Add non-matched File 2 rows at the bottom
            int nonMatchCount = file2Data.Count;
            if (nonMatchCount > 0)
            {
                // Find the last row with data
                int lastFilledRow = outputSheet.Dimension?.End.Row ?? 1;
                
                // Add a blank row, then the header
                int headerRow = lastFilledRow + 2;
                outputSheet.Cells[headerRow, 1].Value = "No Matches Found";
                outputSheet.Cells[headerRow, 1].Style.Font.Bold = true;
                outputSheet.Cells[headerRow, 1].Style.Font.Size = 12;

                // Write non-matched rows (File 2 data only, starting at the append columns)
                int currentRow = headerRow + 1;
                foreach (var kvp in file2Data)
                {
                    var rowData = kvp.Value;
                    for (int i = 0; i < rowData.RowValues.Length; i++)
                    {
                        outputSheet.Cells[currentRow, appendStartCol + i].Value = rowData.RowValues[i];
                    }
                    currentRow++;
                }
            }

            // Auto-fit columns
            if (outputSheet.Dimension != null)
            {
                outputSheet.Cells[outputSheet.Dimension.Address].AutoFitColumns();
            }

            // Save file
            var saveDialog = new SaveFileDialog
            {
                Filter = "Excel Files (*.xlsx)|*.xlsx",
                Title = "Save Processed Excel File",
                FileName = Path.GetFileNameWithoutExtension(file1Path) + "_merged.xlsx"
            };

            if (saveDialog.ShowDialog() == true)
            {
                outputPackage.SaveAs(new FileInfo(saveDialog.FileName));

                StatusText.Text = $"Exported: {Path.GetFileName(saveDialog.FileName)} — {matchCount} matches, {nonMatchCount} non-matches, {discrepancyCount} discrepancies";
                
                MessageBox.Show($"File saved successfully!\n\n" +
                    $"Matches found: {matchCount}\n" +
                    $"Unmatched File 2 rows: {nonMatchCount}" + (nonMatchCount > 0 ? " (listed at bottom)" : "") + "\n" +
                    $"Discrepancies found: {discrepancyCount}\n\n" +
                    $"File 2 data was appended starting at column {GetColumnLetter(appendStartCol)}\n" +
                    (discrepancyCount > 0 ? "Discrepancies are highlighted in yellow." : ""),
                    "Export Complete", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            else
            {
                StatusText.Text = "Export cancelled.";
            }
        }

        private static string GetCellText(ExcelWorksheet sheet, int row, int col)
        {
            var val = sheet.Cells[row, col].Value;
            return val?.ToString() ?? string.Empty;
        }

        private static string NormalizeForComparison(string value, string ignoreChars, List<string>? ignoreWords = null)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;

            string result = value;

            // Remove each character that should be ignored
            foreach (char c in ignoreChars)
            {
                result = result.Replace(c.ToString(), "");
            }

            // Remove each word that should be ignored (case-insensitive)
            if (ignoreWords != null)
            {
                foreach (string word in ignoreWords)
                {
                    if (!string.IsNullOrEmpty(word))
                    {
                        // Use regex for case-insensitive whole word replacement
                        result = System.Text.RegularExpressions.Regex.Replace(
                            result, 
                            System.Text.RegularExpressions.Regex.Escape(word), 
                            "", 
                            System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                    }
                }
            }

            // Convert to lowercase and trim
            return result.ToLowerInvariant().Trim();
        }

        private static object?[] ExtractRowRange(ExcelWorksheet sheet, int row, int startCol, int endCol)
        {
            var values = new object?[endCol - startCol + 1];
            for (int col = startCol; col <= endCol; col++)
            {
                values[col - startCol] = sheet.Cells[row, col].Value;
            }
            return values;
        }

        #endregion

        #region Helper Classes

        private class File2RowData
        {
            public int OriginalRow { get; set; }
            public object?[] RowValues { get; set; } = Array.Empty<object?>();
        }

        private class DiscrepancyCheckRow
        {
            public StackPanel? Panel { get; set; }
            public System.Windows.Controls.Border? Border { get; set; }
            public ComboBox? File1ColumnCombo { get; set; }
            public ComboBox? File2ColumnCombo { get; set; }
            public TextBox? IgnoreCharsBox { get; set; }
            public StackPanel? IgnoreWordsPanel { get; set; }
            public List<TextBox> IgnoreWordBoxes { get; set; } = new();
        }

        private class DiscrepancyCheckConfig
        {
            public string File1Column { get; set; } = "";
            public string File2Column { get; set; } = "";
            public string IgnoreChars { get; set; } = "";
            public List<string> IgnoreWords { get; set; } = new();
        }

        private class IgnoreWordRow
        {
            public StackPanel? Panel { get; set; }
            public TextBox? WordBox { get; set; }
        }

        private class ColumnPreviewData
        {
            public string ColumnHeader { get; set; } = "";
            public List<string> Values { get; set; } = new();
            public bool IsSelected { get; set; }
            public System.Windows.Media.Brush Background { get; set; } = System.Windows.Media.Brushes.Transparent;
            public System.Windows.Media.Brush HeaderForeground { get; set; } = System.Windows.Media.Brushes.Black;
        }

        #endregion
    }
}
