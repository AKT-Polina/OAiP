```c#
 public void ExportToCsv(DataGridView dgv, string separator = ";")
 {
     if (dgv.Rows.Count == 0)
     {
         MessageBox.Show("Нет данных для экспорта.", "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
         return;
     }

         if (saveFileDialog.ShowDialog() == DialogResult.OK)
         {
             try
             {
                 // Encoding.UTF8 с BOM (true) нужен, чтобы Excel корректно открывал кириллицу
                 using (StreamWriter sw = new StreamWriter(saveFileDialog.FileName, false, new UTF8Encoding(true)))
                 {
                     // 1. Записываем заголовки видимых столбцов
                     var visibleColumns = dgv.Columns.Cast<DataGridViewColumn>()
                                                     .Where(c => c.Visible)
                                                     .ToList();

                     string headerLine = string.Join(separator, visibleColumns.Select(c => EscapeCsvValue(c.HeaderText, separator)));
                     sw.WriteLine(headerLine);

                     // 2. Записываем строки данных
                     foreach (DataGridViewRow row in dgv.Rows)
                     {
                         if (row.IsNewRow) continue; // Пропускаем пустую строку в конце таблицы

                         var cells = visibleColumns.Select(col =>
                         {
                             var val = row.Cells[col.Index].Value;
                             return EscapeCsvValue(val?.ToString() ?? string.Empty, separator);
                         });

                         sw.WriteLine(string.Join(separator, cells));
                     }
                 }

                 MessageBox.Show("Данные успешно сохранены!", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
             }
             catch (Exception ex)
             {
                 MessageBox.Show($"Ошибка при сохранении: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
             }
     }
 }

 // Вспомогательный метод для экранирования спецсимволов (кавычек, переносов строк и разделителей)
 private string EscapeCsvValue(string value, string separator)
 {
     if (value.Contains(separator) || value.Contains("\"") || value.Contains("\n") || value.Contains("\r"))
     {
         value = value.Replace("\"", "\"\"");
         return $"\"{value}\"";
     }
     return value;
 }

```
