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
        private int nVars;
        private int nCons;

        private double[] lastSolution;
        private double lastObjective;
        private string lastStatus = "";
        private bool lastIsMax = true;

        public MainWindow()
        {
            InitializeComponent();
            CreateTable(2, 3);
        }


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
            tbStatus.Text = $"Таблица {nCons}×{nVars} создана. Выберите знаки ограничений.";
        }

        private void BtnClear_Click(object sender, RoutedEventArgs e)
        {
            if (inputTable == null) return;
            for (int i = 0; i < nCons; i++)
            {
                for (int j = 0; j < nVars; j++)
                    inputTable.Rows[i][j] = "0";
                inputTable.Rows[i]["Знак"] = "≤";
                inputTable.Rows[i]["RHS"] = "0";
            }
            for (int j = 0; j < nVars; j++)
                inputTable.Rows[nCons][j] = "0";

            tbResult.Text = "";
            btnExportExcel.IsEnabled = false;
            tbStatus.Text = "Таблица очищена.";
        }

        private void CreateTable(int vars, int cons)
        {
            nVars = vars;
            nCons = cons;

            inputTable = new DataTable();

            for (int j = 0; j < vars; j++)
                inputTable.Columns.Add($"x{j + 1}", typeof(string));

            inputTable.Columns.Add("Знак", typeof(string));

            inputTable.Columns.Add("RHS", typeof(string));

            for (int i = 0; i < cons; i++)
            {
                var r = inputTable.NewRow();
                for (int j = 0; j < vars; j++)
                    r[j] = "0";
                r["Знак"] = "≤";
                r["RHS"] = "0";
                inputTable.Rows.Add(r);
            }

            var obj = inputTable.NewRow();
            for (int j = 0; j < vars; j++)
                obj[j] = "0";
            obj["Знак"] = "";
            obj["RHS"] = "";
            inputTable.Rows.Add(obj);

            dgInput.Columns.Clear();
            dgInput.ItemsSource = null;

            for (int j = 0; j < vars; j++)
            {
                dgInput.Columns.Add(new DataGridTextColumn
                {
                    Header = $"x{j + 1}",
                    Binding = new System.Windows.Data.Binding($"[{j}]"),
                    Width = 70
                });
            }

            var signCol = new DataGridTemplateColumn { Header = "Знак", Width = 70 };
            var signFactory = new FrameworkElementFactory(typeof(ComboBox));
            signFactory.SetValue(ComboBox.ItemsSourceProperty, new[] { "≤", "≥", "=" });
            signFactory.SetBinding(ComboBox.SelectedItemProperty,
                new System.Windows.Data.Binding("Знак") { UpdateSourceTrigger = UpdateSourceTrigger.PropertyChanged });
            signFactory.SetValue(ComboBox.IsEditableProperty, false);
            signCol.CellTemplate = new DataTemplate { VisualTree = signFactory };
            dgInput.Columns.Add(signCol);

            dgInput.Columns.Add(new DataGridTextColumn
            {
                Header = "RHS (b)",
                Binding = new System.Windows.Data.Binding("RHS"),
                Width = 80
            });

            dgInput.ItemsSource = inputTable.DefaultView;

            dgInput.LoadingRow += (s, e) =>
            {
                int idx = e.Row.GetIndex();
                e.Row.Header = idx < nCons ? $"Огр.{idx + 1}" : "Цель (c)";
            };
        }


        private bool ReadData(out double[,] A, out double[] b, out string[] signs, out double[] c, out bool isMax)
        {
            A = null; b = null; signs = null; c = null; isMax = true;
            try
            {
                nCons = inputTable.Rows.Count - 1;
                nVars = inputTable.Columns.Count - 2; 

                A = new double[nCons, nVars];
                b = new double[nCons];
                signs = new string[nCons];
                c = new double[nVars];
                isMax = rbMax.IsChecked == true;

                for (int i = 0; i < nCons; i++)
                {
                    for (int j = 0; j < nVars; j++)
                    {
                        string val = inputTable.Rows[i][j].ToString().Replace(',', '.');
                        if (!double.TryParse(val, NumberStyles.Any, CultureInfo.InvariantCulture, out A[i, j]))
                            throw new Exception($"Ошибка коэффициента в ограничении {i + 1}, x{j + 1}");
                    }

                    signs[i] = inputTable.Rows[i]["Знак"].ToString().Trim();
                    if (signs[i] != "≤" && signs[i] != "≥" && signs[i] != "=")
                        signs[i] = "≤";

                    string bVal = inputTable.Rows[i]["RHS"].ToString().Replace(',', '.');
                    if (!double.TryParse(bVal, NumberStyles.Any, CultureInfo.InvariantCulture, out b[i]))
                        throw new Exception($"Ошибка RHS в ограничении {i + 1}");
                }

                for (int j = 0; j < nVars; j++)
                {
                    string cVal = inputTable.Rows[nCons][j].ToString().Replace(',', '.');
                    if (!double.TryParse(cVal, NumberStyles.Any, CultureInfo.InvariantCulture, out c[j]))
                        throw new Exception($"Ошибка коэффициента цели при x{j + 1}");
                }
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка данных");
                return false;
            }
        }


        private void BtnSolve_Click(object sender, RoutedEventArgs e)
        {
            if (!ReadData(out double[,] A, out double[] b, out string[] signs, out double[] c, out bool isMax))
                return;

            try
            {
                var result = TwoPhaseSimplex(A, b, signs, c, isMax);

                lastSolution = result.x;
                lastObjective = result.obj;
                lastStatus = result.status;
                lastIsMax = isMax;
                btnExportExcel.IsEnabled = true;

                var sb = new StringBuilder();
                sb.AppendLine($"Симплекс-метод  →  {(isMax ? "МАКСИМУМ" : "МИНИМУМ")}");
                sb.AppendLine(new string('─', 55));
                sb.AppendLine($"Статус: {result.status}");
                sb.AppendLine();

                if (result.status.Contains("Оптимум"))
                {
                    sb.AppendLine("Оптимальный план:");
                    for (int i = 0; i < lastSolution.Length; i++)
                        sb.AppendLine($"   x{i + 1} = {lastSolution[i]:0.####}");
                    sb.AppendLine();
                    sb.AppendLine($"Оптимальное значение F = {lastObjective:0.####}");
                }
                else
                {
                    sb.AppendLine(result.message);
                }

                tbResult.Text = sb.ToString();
                tbStatus.Text = result.status + (result.status.Contains("Оптимум") ? $"   F* = {lastObjective:0.##}" : "");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка при решении:\n" + ex.Message, "Ошибка");
            }
        }


        private (double[] x, double obj, string status, string message)
            TwoPhaseSimplex(double[,] Aorig, double[] borig, string[] signs, double[] corig, bool isMax)
        {
            int m = borig.Length;
            int n = corig.Length;


            var A = new List<double[]>();
            var b = new List<double>();
            var artif = new List<int>(); 

            int slackCount = 0;
            int artificialCount = 0;

            for (int i = 0; i < m; i++)
            {
                if (signs[i] == "≤") slackCount++;
                else if (signs[i] == "≥") { slackCount++; artificialCount++; }
                else artificialCount++;
            }

            int totalExtra = slackCount + artificialCount;
            int totalCols = n + totalExtra; 

            double[,] M = new double[m, totalCols + 1]; 
            int slackIdx = n;
            int artIdx = n + slackCount;
            int[] basis = new int[m];

            for (int i = 0; i < m; i++)
            {
                double bi = borig[i];
                double signMul = 1.0;

                if (bi < 0)
                {
                    bi = -bi;
                    signMul = -1.0;
                    if (signs[i] == "≤") signs[i] = "≥";
                    else if (signs[i] == "≥") signs[i] = "≤";
                }

                for (int j = 0; j < n; j++)
                    M[i, j] = signMul * Aorig[i, j];

                M[i, totalCols] = bi;

                if (signs[i] == "≤")
                {
                    M[i, slackIdx] = 1.0;
                    basis[i] = slackIdx;
                    slackIdx++;
                }
                else if (signs[i] == "≥")
                {
                    M[i, slackIdx] = -1.0; 
                    M[i, artIdx] = 1.0;   
                    basis[i] = artIdx;
                    artif.Add(artIdx);
                    slackIdx++;
                    artIdx++;
                }
                else 
                {
                    M[i, artIdx] = 1.0;
                    basis[i] = artIdx;
                    artif.Add(artIdx);
                    artIdx++;
                }
            }

            bool needPhase1 = artif.Count > 0;

            if (needPhase1)
            {
                double[] phase1 = new double[totalCols + 1];
                foreach (int a in artif)
                    phase1[a] = 1.0; 

                for (int i = 0; i < m; i++)
                {
                    if (artif.Contains(basis[i]))
                    {
                        for (int j = 0; j <= totalCols; j++)
                            phase1[j] -= M[i, j];
                    }
                }

                var (ok, newBasis, newM) = RunSimplex(M, phase1, basis, totalCols, true); 
                if (!ok)
                    return (null, 0, "Нет допустимых решений", "Фаза 1 не нашла допустимый базис.");

                if (Math.Abs(newM[m, totalCols]) > 1e-8)
                    return (null, 0, "Нет допустимых решений", "Искусственные переменные не удалось вывести из базиса.");

                M = newM;
                basis = newBasis;

                foreach (int a in artif)
                    for (int i = 0; i <= m; i++)
                        M[i, a] = 0;
            }

            double[] phase2 = new double[totalCols + 1];
            for (int j = 0; j < n; j++)
                phase2[j] = isMax ? -corig[j] : corig[j];

            for (int i = 0; i < m; i++)
            {
                int bi = basis[i];
                if (bi < n) 
                {
                    double coef = isMax ? -corig[bi] : corig[bi];
                    for (int j = 0; j <= totalCols; j++)
                        phase2[j] -= coef * M[i, j];
                }
            }

            var (ok2, finalBasis, finalM) = RunSimplex(M, phase2, basis, totalCols, !isMax);

            if (!ok2)
                return (null, 0, "Неограниченно", "Целевая функция не ограничена.");

            double[] x = new double[n];
            for (int i = 0; i < m; i++)
            {
                if (finalBasis[i] < n)
                    x[finalBasis[i]] = finalM[i, totalCols];
            }

            double obj = isMax ? finalM[m, totalCols] : -finalM[m, totalCols];
            if (!isMax) obj = -obj;
            obj = 0;
            for (int j = 0; j < n; j++)
                obj += corig[j] * x[j];

            return (x, obj, "Оптимум найден", "");
        }

        private (bool success, int[] basis, double[,] tableau)
            RunSimplex(double[,] M, double[] objRow, int[] basis, int totalCols, bool minimize)
        {
            int m = M.GetLength(0);
            double[,] tab = new double[m + 1, totalCols + 1];

            for (int i = 0; i < m; i++)
                for (int j = 0; j <= totalCols; j++)
                    tab[i, j] = M[i, j];

            for (int j = 0; j <= totalCols; j++)
                tab[m, j] = objRow[j];

            int[] bas = (int[])basis.Clone();
            const int maxIter = 500;
            int iter = 0;

            while (iter++ < maxIter)
            {
                int pivotCol = -1;
                double best = 0;

                for (int j = 0; j < totalCols; j++)
                {
                    double val = tab[m, j];
                    if (minimize)
                    {
                        if (val > best + 1e-12) { best = val; pivotCol = j; }
                    }
                    else
                    {
                        if (val < best - 1e-12) { best = val; pivotCol = j; }
                    }
                }

                if (pivotCol == -1)
                    return (true, bas, tab); 

                int pivotRow = -1;
                double minRatio = double.MaxValue;

                for (int i = 0; i < m; i++)
                {
                    if (tab[i, pivotCol] > 1e-12)
                    {
                        double ratio = tab[i, totalCols] / tab[i, pivotCol];
                        if (ratio < minRatio - 1e-12)
                        {
                            minRatio = ratio;
                            pivotRow = i;
                        }
                    }
                }

                if (pivotRow == -1)
                    return (false, bas, tab); 

                double piv = tab[pivotRow, pivotCol];
                for (int j = 0; j <= totalCols; j++)
                    tab[pivotRow, j] /= piv;

                for (int i = 0; i <= m; i++)
                {
                    if (i == pivotRow) continue;
                    double f = tab[i, pivotCol];
                    for (int j = 0; j <= totalCols; j++)
                        tab[i, j] -= f * tab[pivotRow, j];
                }

                bas[pivotRow] = pivotCol;
            }

            return (false, bas, tab); 
        }



        private void BtnImport_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Filter = "CSV (*.csv)|*.csv", Title = "Импорт ЗЛП" };
            if (dlg.ShowDialog() != true) return;

            try
            {
                var lines = File.ReadAllLines(dlg.FileName, Encoding.UTF8)
                                .Where(l => !string.IsNullOrWhiteSpace(l)).ToArray();
                char sep = lines[0].Contains(';') ? ';' : ',';

                var head = lines[0].Split(sep);
                int m = int.Parse(head[0].Trim());
                int n = int.Parse(head[1].Trim());
                bool isMax = head.Length < 3 || head[2].Trim().ToLower().StartsWith("max");

                rbMax.IsChecked = isMax;
                rbMin.IsChecked = !isMax;

                CreateTable(n, m);

                for (int i = 0; i < m; i++)
                {
                    var vals = lines[1 + i].Split(sep);
                    for (int j = 0; j < n; j++)
                        inputTable.Rows[i][j] = vals[j].Trim().Replace('.', ',');
                    inputTable.Rows[i]["Знак"] = vals[n].Trim();
                    inputTable.Rows[i]["RHS"] = vals[n + 1].Trim().Replace('.', ',');
                }

                var cvals = lines[1 + m].Split(sep);
                for (int j = 0; j < n; j++)
                    inputTable.Rows[m][j] = cvals[j].Trim().Replace('.', ',');

                tbVars.Text = n.ToString();
                tbCons.Text = m.ToString();
                tbStatus.Text = "Данные загружены из CSV.";
                tbResult.Text = "";
                btnExportExcel.IsEnabled = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка CSV:\n" + ex.Message, "Ошибка");
            }
        }

        private void BtnExportCsv_Click(object sender, RoutedEventArgs e)
        {
            if (inputTable == null) return;
            var dlg = new SaveFileDialog { Filter = "CSV (*.csv)|*.csv", FileName = $"LP_{DateTime.Now:yyyyMMdd_HHmm}.csv" };
            if (dlg.ShowDialog() != true) return;

            try
            {
                var sb = new StringBuilder();
                sb.AppendLine($"{nCons};{nVars};{(rbMax.IsChecked == true ? "max" : "min")}");

                for (int i = 0; i < nCons; i++)
                {
                    for (int j = 0; j < nVars; j++)
                        sb.Append(inputTable.Rows[i][j].ToString().Replace(',', '.') + ";");
                    sb.Append(inputTable.Rows[i]["Знак"] + ";");
                    sb.AppendLine(inputTable.Rows[i]["RHS"].ToString().Replace(',', '.'));
                }

                for (int j = 0; j < nVars; j++)
                {
                    sb.Append(inputTable.Rows[nCons][j].ToString().Replace(',', '.'));
                    if (j < nVars - 1) sb.Append(";");
                }
                sb.AppendLine();

                File.WriteAllText(dlg.FileName, sb.ToString(), Encoding.UTF8);
                MessageBox.Show("CSV сохранён.", "Экспорт");
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        private void BtnExportExcel_Click(object sender, RoutedEventArgs e)
        {
            if (lastSolution == null)
            {
                MessageBox.Show("Сначала решите задачу.", "Нет данных");
                return;
            }

            var dlg = new SaveFileDialog
            {
                Filter = "Excel (*.xls)|*.xls",
                FileName = $"Simplex_{DateTime.Now:yyyyMMdd_HHmm}.xls"
            };
            if (dlg.ShowDialog() != true) return;

            try
            {
                var sb = new StringBuilder();
                sb.AppendLine("<html><head><meta charset=\"utf-8\"></head><body>");
                sb.AppendLine($"<h3>Симплекс-метод → {(lastIsMax ? "Максимум" : "Минимум")}</h3>");
                sb.AppendLine($"<p><b>Статус:</b> {lastStatus}</p>");

                if (lastStatus.Contains("Оптимум"))
                {
                    sb.AppendLine("<table border=\"1\" cellpadding=\"5\"><tr><th>Переменная</th><th>Значение</th></tr>");
                    for (int i = 0; i < lastSolution.Length; i++)
                        sb.AppendLine($"<tr><td>x{i + 1}</td><td>{lastSolution[i]:0.####}</td></tr>");
                    sb.AppendLine("</table>");
                    sb.AppendLine($"<p><b>F* = {lastObjective:0.####}</b></p>");
                }
                sb.AppendLine("</body></html>");
                File.WriteAllText(dlg.FileName, sb.ToString(), Encoding.UTF8);
                MessageBox.Show("Файл сохранён. Откройте в Excel.", "Экспорт");
            }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }
    }
}

