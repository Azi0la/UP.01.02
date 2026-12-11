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
        private int nVars;          // количество переменных
        private int nCons;          // количество ограничений

        // Результат последнего решения
        private double[] lastSolution;
        private double lastObjective;
        private string lastStatus = "";

        public MainWindow()
        {
            InitializeComponent();
            CreateTable(2, 3);
        }

        // ===================== СОЗДАНИЕ / ОЧИСТКА ТАБЛИЦЫ =====================

        private void BtnCreate_Click(object sender, RoutedEventArgs e)
        {
            if (!int.TryParse(tbVars.Text, out nVars) || nVars < 1 ||
                !int.TryParse(tbCons.Text, out nCons) || nCons < 1)
            {
                MessageBox.Show("Введите корректные положительные числа.", "Ошибка");
                return;
            }
            CreateTable(nVars, nCons);
            tbResult.Text = "";
            btnExportExcel.IsEnabled = false;
            tbStatus.Text = $"Таблица {nCons} ограничений × {nVars} переменных создана.";
        }

        private void BtnClear_Click(object sender, RoutedEventArgs e)
        {
            if (inputTable == null) return;
            foreach (DataRow row in inputTable.Rows)
                for (int c = 0; c < inputTable.Columns.Count; c++)
                    row[c] = "0";
            tbResult.Text = "";
            btnExportExcel.IsEnabled = false;
            tbStatus.Text = "Таблица очищена.";
        }

        private void CreateTable(int vars, int cons)
        {
            nVars = vars;
            nCons = cons;
            inputTable = new DataTable();

            // Столбцы: x1..xn + RHS
            for (int j = 0; j < vars; j++)
                inputTable.Columns.Add($"x{j + 1}", typeof(string));
            inputTable.Columns.Add("RHS (b)", typeof(string));

            // Строки ограничений
            for (int i = 0; i < cons; i++)
            {
                var r = inputTable.NewRow();
                for (int j = 0; j <= vars; j++)
                    r[j] = "0";
                inputTable.Rows.Add(r);
            }

            // Строка целевой функции (c)
            var objRow = inputTable.NewRow();
            for (int j = 0; j < vars; j++)
                objRow[j] = "0";
            objRow[vars] = "";          // RHS цели пустой
            inputTable.Rows.Add(objRow);

            dgInput.ItemsSource = inputTable.DefaultView;

            dgInput.LoadingRow += (s, e) =>
            {
                int idx = e.Row.GetIndex();
                if (idx < nCons)
                    e.Row.Header = $"Огр.{idx + 1}";
                else
                    e.Row.Header = "Цель (c) → max";
            };
        }

        // ===================== ЧТЕНИЕ ДАННЫХ =====================

        private bool ReadData(out double[,] A, out double[] b, out double[] c)
        {
            A = null; b = null; c = null;
            try
            {
                nCons = inputTable.Rows.Count - 1;
                nVars = inputTable.Columns.Count - 1;

                A = new double[nCons, nVars];
                b = new double[nCons];
                c = new double[nVars];

                for (int i = 0; i < nCons; i++)
                {
                    for (int j = 0; j < nVars; j++)
                    {
                        string val = inputTable.Rows[i][j].ToString().Replace(',', '.');
                        if (!double.TryParse(val, NumberStyles.Any, CultureInfo.InvariantCulture, out A[i, j]))
                            throw new Exception($"Ошибка в коэффициенте ограничения {i + 1}, переменная x{j + 1}");
                    }
                    string bVal = inputTable.Rows[i][nVars].ToString().Replace(',', '.');
                    if (!double.TryParse(bVal, NumberStyles.Any, CultureInfo.InvariantCulture, out b[i]))
                        throw new Exception($"Ошибка в правой части ограничения {i + 1}");
                    if (b[i] < 0)
                        throw new Exception("Правые части ограничений должны быть ≥ 0 (для данной реализации).");
                }

                for (int j = 0; j < nVars; j++)
                {
                    string cVal = inputTable.Rows[nCons][j].ToString().Replace(',', '.');
                    if (!double.TryParse(cVal, NumberStyles.Any, CultureInfo.InvariantCulture, out c[j]))
                        throw new Exception($"Ошибка в коэффициенте целевой функции при x{j + 1}");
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

        private void BtnSolve_Click(object sender, RoutedEventArgs e)
        {
            if (!ReadData(out double[,] A, out double[] b, out double[] c))
                return;

            try
            {
                var result = SimplexMaximize(A, b, c);
                lastSolution = result.x;
                lastObjective = result.obj;
                lastStatus = result.status;
                btnExportExcel.IsEnabled = true;

                var sb = new StringBuilder();
                sb.AppendLine("Симплекс-метод (максимизация)");
                sb.AppendLine(new string('─', 50));
                sb.AppendLine($"Статус: {result.status}");
                sb.AppendLine();

                if (result.status == "Оптимум найден")
                {
                    sb.AppendLine("Оптимальный план:");
                    for (int i = 0; i < lastSolution.Length; i++)
                        sb.AppendLine($"  x{i + 1} = {lastSolution[i]:0.####}");
                    sb.AppendLine();
                    sb.AppendLine($"Максимальное значение целевой функции F = {lastObjective:0.####}");
                }
                else
                {
                    sb.AppendLine(result.message);
                }

                tbResult.Text = sb.ToString();
                tbStatus.Text = result.status + (result.status == "Оптимум найден" ? $"  F* = {lastObjective:0.##}" : "");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка при решении:\n" + ex.Message, "Ошибка");
            }
        }

        // ===================== СИМПЛЕКС-МЕТОД =====================

        private (double[] x, double obj, string status, string message)
            SimplexMaximize(double[,] A, double[] b, double[] c)
        {
            int m = b.Length;       // ограничений
            int n = c.Length;       // исходных переменных

            // Создаём расширенную таблицу: m строк, n + m + 1 столбцов (переменные + слабые + RHS)
            // Столбцы: x1..xn, s1..sm, RHS
            int totalVars = n + m;
            double[,] tableau = new double[m + 1, totalVars + 1];

            // Заполняем ограничения + слабые переменные
            for (int i = 0; i < m; i++)
            {
                for (int j = 0; j < n; j++)
                    tableau[i, j] = A[i, j];
                tableau[i, n + i] = 1.0;          // слабая переменная
                tableau[i, totalVars] = b[i];    // RHS
            }

            // Целевая строка (для max храним -c, чтобы искать минимальный отрицательный)
            for (int j = 0; j < n; j++)
                tableau[m, j] = -c[j];
            // слабые в целевой = 0
            tableau[m, totalVars] = 0;           // текущее значение F

            // Базис: изначально слабые переменные
            int[] basis = new int[m];
            for (int i = 0; i < m; i++)
                basis[i] = n + i;                // индексы слабых

            const int maxIter = 1000;
            int iter = 0;

            while (iter++ < maxIter)
            {
                // Ищем ведущий столбец (самый отрицательный в целевой строке)
                int pivotCol = -1;
                double minVal = 0;
                for (int j = 0; j < totalVars; j++)
                {
                    if (tableau[m, j] < minVal - 1e-12)
                    {
                        minVal = tableau[m, j];
                        pivotCol = j;
                    }
                }

                if (pivotCol == -1)
                {
                    // Оптимум
                    double[] solution = new double[n];
                    for (int i = 0; i < m; i++)
                    {
                        if (basis[i] < n)
                            solution[basis[i]] = tableau[i, totalVars];
                    }
                    double obj = tableau[m, totalVars];
                    return (solution, obj, "Оптимум найден", "");
                }

                // Ищем ведущую строку (минимальное положительное отношение)
                int pivotRow = -1;
                double minRatio = double.MaxValue;
                for (int i = 0; i < m; i++)
                {
                    if (tableau[i, pivotCol] > 1e-12)
                    {
                        double ratio = tableau[i, totalVars] / tableau[i, pivotCol];
                        if (ratio < minRatio)
                        {
                            minRatio = ratio;
                            pivotRow = i;
                        }
                    }
                }

                if (pivotRow == -1)
                    return (null, 0, "Неограниченно", "Целевая функция не ограничена сверху.");

                // Пересчёт таблицы
                double pivot = tableau[pivotRow, pivotCol];

                // Нормируем ведущую строку
                for (int j = 0; j <= totalVars; j++)
                    tableau[pivotRow, j] /= pivot;

                // Обнуляем остальные элементы столбца
                for (int i = 0; i <= m; i++)
                {
                    if (i == pivotRow) continue;
                    double factor = tableau[i, pivotCol];
                    for (int j = 0; j <= totalVars; j++)
                        tableau[i, j] -= factor * tableau[pivotRow, j];
                }

                basis[pivotRow] = pivotCol;
            }

            return (null, 0, "Превышено число итераций", "Возможно зацикливание.");
        }

        // ===================== ИМПОРТ CSV =====================
        /*
         * Формат:
         * Первая строка: m;n          (ограничений;переменных)
         * Далее m строк: a_i1;a_i2;...;a_in;b_i
         * Последняя строка: c1;c2;...;cn
         */
        private void BtnImport_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog
            {
                Filter = "CSV файлы (*.csv)|*.csv|Все файлы (*.*)|*.*",
                Title = "Импорт ЗЛП"
            };
            if (dlg.ShowDialog() != true) return;

            try
            {
                var lines = File.ReadAllLines(dlg.FileName, Encoding.UTF8)
                                .Where(l => !string.IsNullOrWhiteSpace(l))
                                .ToArray();

                char sep = lines[0].Contains(';') ? ';' : ',';

                var first = lines[0].Split(sep);
                int m = int.Parse(first[0].Trim());
                int n = int.Parse(first[1].Trim());

                CreateTable(n, m);

                // ограничения
                for (int i = 0; i < m; i++)
                {
                    var vals = lines[1 + i].Split(sep);
                    for (int j = 0; j < n; j++)
                        inputTable.Rows[i][j] = vals[j].Trim().Replace('.', ',');
                    inputTable.Rows[i][n] = vals[n].Trim().Replace('.', ',');
                }

                // целевая
                var cVals = lines[1 + m].Split(sep);
                for (int j = 0; j < n; j++)
                    inputTable.Rows[m][j] = cVals[j].Trim().Replace('.', ',');

                tbVars.Text = n.ToString();
                tbCons.Text = m.ToString();
                tbStatus.Text = "Данные успешно загружены из CSV.";
                tbResult.Text = "";
                btnExportExcel.IsEnabled = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка чтения CSV:\n" + ex.Message, "Ошибка");
            }
        }

        // ===================== ЭКСПОРТ CSV =====================

        private void BtnExportCsv_Click(object sender, RoutedEventArgs e)
        {
            if (inputTable == null) return;

            var dlg = new SaveFileDialog
            {
                Filter = "CSV файлы (*.csv)|*.csv",
                FileName = $"LP_{DateTime.Now:yyyyMMdd_HHmm}.csv"
            };
            if (dlg.ShowDialog() != true) return;

            try
            {
                var sb = new StringBuilder();
                sb.AppendLine($"{nCons};{nVars}");

                for (int i = 0; i < nCons; i++)
                {
                    for (int j = 0; j < nVars; j++)
                        sb.Append(inputTable.Rows[i][j].ToString().Replace(',', '.') + ";");
                    sb.AppendLine(inputTable.Rows[i][nVars].ToString().Replace(',', '.'));
                }

                for (int j = 0; j < nVars; j++)
                {
                    sb.Append(inputTable.Rows[nCons][j].ToString().Replace(',', '.'));
                    if (j < nVars - 1) sb.Append(";");
                }
                sb.AppendLine();

                File.WriteAllText(dlg.FileName, sb.ToString(), Encoding.UTF8);
                MessageBox.Show("CSV успешно сохранён.", "Экспорт");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка");
            }
        }

        // ===================== ЭКСПОРТ РЕЗУЛЬТАТА В EXCEL =====================

        private void BtnExportExcel_Click(object sender, RoutedEventArgs e)
        {
            if (lastSolution == null && lastStatus != "Оптимум найден")
            {
                MessageBox.Show("Сначала успешно решите задачу.", "Нет данных");
                return;
            }

            var dlg = new SaveFileDialog
            {
                Filter = "Excel файлы (*.xls)|*.xls",
                FileName = $"Simplex_Result_{DateTime.Now:yyyyMMdd_HHmm}.xls"
            };
            if (dlg.ShowDialog() != true) return;

            try
            {
                var sb = new StringBuilder();
                sb.AppendLine("<html xmlns:o=\"urn:schemas-microsoft-com:office:office\"");
                sb.AppendLine("xmlns:x=\"urn:schemas-microsoft-com:office:excel\"");
                sb.AppendLine("xmlns=\"http://www.w3.org/TR/REC-html40\">");
                sb.AppendLine("<head><meta charset=\"utf-8\"></head><body>");
                sb.AppendLine("<h3>Результат решения ЗЛП симплекс-методом</h3>");
                sb.AppendLine($"<p><b>Статус:</b> {lastStatus}</p>");

                if (lastStatus == "Оптимум найден")
                {
                    sb.AppendLine("<table border=\"1\" cellpadding=\"5\" cellspacing=\"0\">");
                    sb.AppendLine("<tr><th>Переменная</th><th>Значение</th></tr>");
                    for (int i = 0; i < lastSolution.Length; i++)
                        sb.AppendLine($"<tr><td>x{i + 1}</td><td>{lastSolution[i]:0.####}</td></tr>");
                    sb.AppendLine("</table>");
                    sb.AppendLine($"<p><b>Максимальное значение F = {lastObjective:0.####}</b></p>");
                }

                sb.AppendLine("</body></html>");
                File.WriteAllText(dlg.FileName, sb.ToString(), Encoding.UTF8);
                MessageBox.Show("Файл успешно сохранён.\nОткройте его в Excel.", "Экспорт");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка");
            }
        }
    }
}

