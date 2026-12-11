using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;

namespace UP._01._02
{
    /// <summary>
    /// Логика взаимодействия для MainWindow.xaml
    /// </summary>

    public partial class MainWindow : Window
    {
        private DataTable inputTable;
        private int m, n;                       // поставщики, потребители
        private double[,] costs;
        private double[] supply;
        private double[] demand;

        // Результат последнего решения (для экспорта)
        private double[,] lastPlan;
        private double lastTotalCost;
        private string lastMethodName = "";
        private bool lastHadDummyRow;
        private bool lastHadDummyCol;

        public MainWindow()
        {
            InitializeComponent();
            CreateEmptyTable(3, 5);
        }

        // ===================== СОЗДАНИЕ / РЕДАКТИРОВАНИЕ ТАБЛИЦЫ =====================

        private void BtnCreateTable_Click(object sender, RoutedEventArgs e)
        {
            if (!int.TryParse(tbRows.Text, out m) || m < 1 ||
                !int.TryParse(tbCols.Text, out n) || n < 1)
            {
                MessageBox.Show("Введите корректные положительные числа строк и столбцов.", "Ошибка");
                return;
            }
            CreateEmptyTable(m, n);
            tbResult.Text = "";
            btnExport.IsEnabled = false;
            tbStatus.Text = $"Таблица {m}×{n} создана. Заполните стоимости, запасы и потребности.";
        }

        private void CreateEmptyTable(int rows, int cols)
        {
            m = rows;
            n = cols;
            inputTable = new DataTable();

            // Столбцы: B1..Bn + "Запасы"
            for (int j = 0; j < cols; j++)
                inputTable.Columns.Add($"B{j + 1}", typeof(string));
            inputTable.Columns.Add("Запасы", typeof(string));

            // Строки A1..Am
            for (int i = 0; i < rows; i++)
            {
                var r = inputTable.NewRow();
                for (int j = 0; j < cols; j++)
                    r[j] = "0";
                r[cols] = "0";          // запас
                inputTable.Rows.Add(r);
            }

            // Строка потребностей
            var demandRow = inputTable.NewRow();
            for (int j = 0; j < cols; j++)
                demandRow[j] = "0";
            demandRow[cols] = "";       // пусто
            inputTable.Rows.Add(demandRow);

            dgInput.ItemsSource = inputTable.DefaultView;

            // Заголовки строк
            dgInput.LoadingRow += (s, e) =>
            {
                if (e.Row.GetIndex() < m)
                    e.Row.Header = $"A{e.Row.GetIndex() + 1}";
                else
                    e.Row.Header = "Потребности";
            };
        }

        // ===================== ЧТЕНИЕ ДАННЫХ ИЗ ТАБЛИЦЫ =====================

        private bool ReadDataFromGrid()
        {
            try
            {
                m = inputTable.Rows.Count - 1;          // последняя строка — потребности
                n = inputTable.Columns.Count - 1;       // последний столбец — запасы

                costs = new double[m, n];
                supply = new double[m];
                demand = new double[n];

                for (int i = 0; i < m; i++)
                {
                    for (int j = 0; j < n; j++)
                    {
                        string val = inputTable.Rows[i][j].ToString().Replace(',', '.');
                        if (!double.TryParse(val, NumberStyles.Any, CultureInfo.InvariantCulture, out costs[i, j]))
                            throw new Exception($"Некорректная стоимость в ячейке A{i + 1}B{j + 1}");
                    }
                    string sVal = inputTable.Rows[i][n].ToString().Replace(',', '.');
                    if (!double.TryParse(sVal, NumberStyles.Any, CultureInfo.InvariantCulture, out supply[i]))
                        throw new Exception($"Некорректный запас A{i + 1}");
                }

                for (int j = 0; j < n; j++)
                {
                    string dVal = inputTable.Rows[m][j].ToString().Replace(',', '.');
                    if (!double.TryParse(dVal, NumberStyles.Any, CultureInfo.InvariantCulture, out demand[j]))
                        throw new Exception($"Некорректная потребность B{j + 1}");
                }

                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка данных");
                return false;
            }
        }

        // ===================== РЕШЕНИЕ =====================

        private void BtnNorthwest_Click(object sender, RoutedEventArgs e)
        {
            if (!ReadDataFromGrid()) return;
            Solve(NorthwestCorner);
            lastMethodName = "Метод северо-западного угла";
        }

        private void BtnMinCost_Click(object sender, RoutedEventArgs e)
        {
            if (!ReadDataFromGrid()) return;
            Solve(MinimumCostMethod);
            lastMethodName = "Метод минимальных элементов";
        }

        private void Solve(Func<double[,], double[], double[], (double[,] plan, double cost, bool dummyRow, bool dummyCol)> solver)
        {
            var (plan, total, dummyRow, dummyCol) = solver(costs, supply, demand);

            lastPlan = plan;
            lastTotalCost = total;
            lastHadDummyRow = dummyRow;
            lastHadDummyCol = dummyCol;
            btnExport.IsEnabled = true;

            // Формирование текста результата
            var sb = new StringBuilder();
            sb.AppendLine(lastMethodName);
            sb.AppendLine(new string('─', 50));

            int rows = plan.GetLength(0);
            int cols = plan.GetLength(1);

            // Заголовок
            sb.Append("     ");
            for (int j = 0; j < cols; j++)
            {
                string name = (dummyCol && j == cols - 1) ? "Фикт." : $"B{j + 1}";
                sb.Append($"{name,8}");
            }
            sb.AppendLine("   Запас");

            for (int i = 0; i < rows; i++)
            {
                string rowName = (dummyRow && i == rows - 1) ? "Фикт." : $"A{i + 1}";
                sb.Append($"{rowName,5}");
                for (int j = 0; j < cols; j++)
                {
                    if (plan[i, j] > 1e-9)
                        sb.Append($"{plan[i, j],8:0.##}");
                    else
                        sb.Append($"{"·",8}");
                }
                double s = (i < supply.Length) ? supply[i] : (dummyRow ? Math.Max(0, demand.Sum() - supply.Sum()) : 0);
                if (dummyRow && i == rows - 1) s = Math.Max(0, demand.Sum() - supply.Sum());
                sb.AppendLine($"  {s,6:0.##}");
            }

            sb.Append("Потр.");
            for (int j = 0; j < cols; j++)
            {
                double d = (j < demand.Length) ? demand[j] : (dummyCol ? Math.Max(0, supply.Sum() - demand.Sum()) : 0);
                if (dummyCol && j == cols - 1) d = Math.Max(0, supply.Sum() - demand.Sum());
                sb.Append($"{d,8:0.##}");
            }
            sb.AppendLine();

            sb.AppendLine();
            sb.AppendLine($"Суммарные транспортные затраты: {total:0.##}");

            if (dummyRow || dummyCol)
                sb.AppendLine("\n(Добавлена фиктивная строка/столбец с нулевыми стоимостями для балансировки)");

            tbResult.Text = sb.ToString();
            tbStatus.Text = $"Решено. Затраты = {total:0.##}";
        }

        // ===================== МЕТОД СЕВЕРО-ЗАПАДНОГО УГЛА =====================

        private (double[,] plan, double cost, bool dummyRow, bool dummyCol)
            NorthwestCorner(double[,] c, double[] a, double[] b)
        {
            int rows = a.Length;
            int cols = b.Length;
            double[] supplyCopy = (double[])a.Clone();
            double[] demandCopy = (double[])b.Clone();
            double sumSupply = a.Sum();
            double sumDemand = b.Sum();

            bool dummyRow = false;
            bool dummyCol = false;

            if (Math.Abs(sumSupply - sumDemand) > 1e-9)
            {
                if (sumSupply < sumDemand)
                {
                    // добавляем фиктивного поставщика
                    Array.Resize(ref supplyCopy, rows + 1);
                    supplyCopy[rows] = sumDemand - sumSupply;

                    var newCosts = new double[rows + 1, cols];
                    for (int r = 0; r < rows; r++)
                        for (int cIdx = 0; cIdx < cols; cIdx++)
                            newCosts[r, cIdx] = c[r, cIdx];

                    c = newCosts;
                    rows++;
                    dummyRow = true;
                }
                else
                {
                    // добавляем фиктивного потребителя
                    Array.Resize(ref demandCopy, cols + 1);
                    demandCopy[cols] = sumSupply - sumDemand;

                    var newCosts = new double[rows, cols + 1];
                    for (int r = 0; r < rows; r++)
                        for (int cIdx = 0; cIdx < cols; cIdx++)
                            newCosts[r, cIdx] = c[r, cIdx];

                    c = newCosts;
                    cols++;
                    dummyCol = true;
                }
            }

            double[,] plan = new double[rows, cols];
            int curRow = 0;
            int curCol = 0;

            while (curRow < rows && curCol < cols)
            {
                double amount = Math.Min(supplyCopy[curRow], demandCopy[curCol]);
                plan[curRow, curCol] = amount;
                supplyCopy[curRow] -= amount;
                demandCopy[curCol] -= amount;

                if (supplyCopy[curRow] < 1e-9)
                    curRow++;
                else
                    curCol++;
            }

            double totalCost = 0;
            for (int r = 0; r < rows; r++)
                for (int cIdx = 0; cIdx < cols; cIdx++)
                    totalCost += plan[r, cIdx] * c[r, cIdx];

            return (plan, totalCost, dummyRow, dummyCol);
        }

        // ===================== МЕТОД МИНИМАЛЬНЫХ ЭЛЕМЕНТОВ =====================

        private (double[,] plan, double cost, bool dummyRow, bool dummyCol)
            MinimumCostMethod(double[,] c, double[] a, double[] b)
        {
            int rows = a.Length;
            int cols = b.Length;
            double[] supplyCopy = (double[])a.Clone();
            double[] demandCopy = (double[])b.Clone();
            double sumSupply = a.Sum();
            double sumDemand = b.Sum();

            bool dummyRow = false;
            bool dummyCol = false;

            if (Math.Abs(sumSupply - sumDemand) > 1e-9)
            {
                if (sumSupply < sumDemand)
                {
                    Array.Resize(ref supplyCopy, rows + 1);
                    supplyCopy[rows] = sumDemand - sumSupply;

                    var newCosts = new double[rows + 1, cols];
                    for (int r = 0; r < rows; r++)
                        for (int cIdx = 0; cIdx < cols; cIdx++)
                            newCosts[r, cIdx] = c[r, cIdx];

                    c = newCosts;
                    rows++;
                    dummyRow = true;
                }
                else
                {
                    Array.Resize(ref demandCopy, cols + 1);
                    demandCopy[cols] = sumSupply - sumDemand;

                    var newCosts = new double[rows, cols + 1];
                    for (int r = 0; r < rows; r++)
                        for (int cIdx = 0; cIdx < cols; cIdx++)
                            newCosts[r, cIdx] = c[r, cIdx];

                    c = newCosts;
                    cols++;
                    dummyCol = true;
                }
            }

            double[,] plan = new double[rows, cols];
            bool[] rowClosed = new bool[rows];
            bool[] colClosed = new bool[cols];

            int remaining = rows + cols;

            while (remaining > 0)
            {
                double minCost = double.MaxValue;
                int bestRow = -1;
                int bestCol = -1;

                for (int r = 0; r < rows; r++)
                {
                    if (rowClosed[r]) continue;

                    for (int cIdx = 0; cIdx < cols; cIdx++)
                    {
                        if (colClosed[cIdx]) continue;

                        if (c[r, cIdx] < minCost)
                        {
                            minCost = c[r, cIdx];
                            bestRow = r;
                            bestCol = cIdx;
                        }
                    }
                }

                if (bestRow < 0) break;

                double amount = Math.Min(supplyCopy[bestRow], demandCopy[bestCol]);
                plan[bestRow, bestCol] = amount;
                supplyCopy[bestRow] -= amount;
                demandCopy[bestCol] -= amount;

                if (supplyCopy[bestRow] < 1e-9)
                {
                    rowClosed[bestRow] = true;
                    remaining--;
                }
                if (demandCopy[bestCol] < 1e-9)
                {
                    colClosed[bestCol] = true;
                    remaining--;
                }
            }

            double totalCost = 0;
            for (int r = 0; r < rows; r++)
                for (int cIdx = 0; cIdx < cols; cIdx++)
                    totalCost += plan[r, cIdx] * c[r, cIdx];

            return (plan, totalCost, dummyRow, dummyCol);
        }
        // ===================== ИМПОРТ CSV =====================
        /*
         * Формат CSV:
         * Первая строка: m;n
         * Далее m строк по n стоимостей (разделитель ; или ,)
         * Затем строка запасов (m чисел)
         * Затем строка потребностей (n чисел)
         *
         * Пример:
         * 3;5
         * 28;27;18;27;24
         * 18;26;27;32;21
         * 27;33;23;31;34
         * 200;250;200
         * 190;100;120;110;130
         */
        private void BtnImportCsv_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog
            {
                Filter = "CSV файлы (*.csv)|*.csv|Все файлы (*.*)|*.*",
                Title = "Импорт данных транспортной задачи"
            };
            if (dlg.ShowDialog() != true) return;

            try
            {
                var lines = File.ReadAllLines(dlg.FileName, Encoding.UTF8)
                                .Where(l => !string.IsNullOrWhiteSpace(l))
                                .ToArray();

                char sep = lines[0].Contains(';') ? ';' : ',';

                var first = lines[0].Split(sep);
                m = int.Parse(first[0].Trim());
                n = int.Parse(first[1].Trim());

                CreateEmptyTable(m, n);

                // стоимости
                for (int i = 0; i < m; i++)
                {
                    var vals = lines[1 + i].Split(sep);
                    for (int j = 0; j < n; j++)
                        inputTable.Rows[i][j] = vals[j].Trim().Replace('.', ',');
                }

                // запасы
                var sup = lines[1 + m].Split(sep);
                for (int i = 0; i < m; i++)
                    inputTable.Rows[i][n] = sup[i].Trim().Replace('.', ',');

                // потребности
                var dem = lines[2 + m].Split(sep);
                for (int j = 0; j < n; j++)
                    inputTable.Rows[m][j] = dem[j].Trim().Replace('.', ',');

                tbRows.Text = m.ToString();
                tbCols.Text = n.ToString();
                tbStatus.Text = "Данные успешно импортированы из CSV.";
                tbResult.Text = "";
                btnExport.IsEnabled = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка чтения CSV:\n" + ex.Message, "Ошибка");
            }
        }

        // ===================== ЭКСПОРТ В EXCEL (HTML → .xls) =====================

        private void BtnExportExcel_Click(object sender, RoutedEventArgs e)
        {
            if (lastPlan == null)
            {
                MessageBox.Show("Сначала решите задачу.", "Нет данных");
                return;
            }

            var dlg = new SaveFileDialog
            {
                Filter = "Excel файлы (*.xls)|*.xls",
                FileName = $"Transport_{lastMethodName.Replace(' ', '_')}_{DateTime.Now:yyyyMMdd_HHmm}.xls",
                Title = "Экспорт результата"
            };
            if (dlg.ShowDialog() != true) return;

            try
            {
                int rows = lastPlan.GetLength(0);
                int cols = lastPlan.GetLength(1);

                var sb = new StringBuilder();
                sb.AppendLine("<html xmlns:o=\"urn:schemas-microsoft-com:office:office\"");
                sb.AppendLine("xmlns:x=\"urn:schemas-microsoft-com:office:excel\"");
                sb.AppendLine("xmlns=\"http://www.w3.org/TR/REC-html40\">");
                sb.AppendLine("<head><meta charset=\"utf-8\"></head><body>");
                sb.AppendLine($"<h3>{lastMethodName}</h3>");
                sb.AppendLine("<table border=\"1\" cellpadding=\"4\" cellspacing=\"0\">");

                // заголовок
                sb.Append("<tr><th></th>");
                for (int j = 0; j < cols; j++)
                {
                    string name = (lastHadDummyCol && j == cols - 1) ? "Фиктивный" : $"B{j + 1}";
                    sb.Append($"<th>{name}</th>");
                }
                sb.AppendLine("<th>Запас</th></tr>");

                for (int i = 0; i < rows; i++)
                {
                    string rName = (lastHadDummyRow && i == rows - 1) ? "Фиктивный" : $"A{i + 1}";
                    sb.Append($"<tr><th>{rName}</th>");
                    for (int j = 0; j < cols; j++)
                    {
                        string val = lastPlan[i, j] > 1e-9 ? lastPlan[i, j].ToString("0.##", CultureInfo.InvariantCulture) : "";
                        sb.Append($"<td align=\"center\">{val}</td>");
                    }
                    double s = i < supply.Length ? supply[i] :
                               (lastHadDummyRow ? Math.Max(0, demand.Sum() - supply.Sum()) : 0);
                    sb.Append($"<td align=\"center\">{s:0.##}</td></tr>");
                }

                // потребности
                sb.Append("<tr><th>Потребности</th>");
                for (int j = 0; j < cols; j++)
                {
                    double d = j < demand.Length ? demand[j] :
                               (lastHadDummyCol ? Math.Max(0, supply.Sum() - demand.Sum()) : 0);
                    sb.Append($"<td align=\"center\">{d:0.##}</td>");
                }
                sb.AppendLine("<td></td></tr>");
                sb.AppendLine("</table>");
                sb.AppendLine($"<p><b>Суммарные затраты: {lastTotalCost:0.##}</b></p>");
                if (lastHadDummyRow || lastHadDummyCol)
                    sb.AppendLine("<p><i>Добавлена фиктивная строка/столбец с нулевыми стоимостями.</i></p>");
                sb.AppendLine("</body></html>");

                File.WriteAllText(dlg.FileName, sb.ToString(), Encoding.UTF8);
                MessageBox.Show("Файл успешно сохранён.\nОткройте его в Excel.", "Экспорт");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка записи файла:\n" + ex.Message, "Ошибка");
            }
        }
    }
}
    
