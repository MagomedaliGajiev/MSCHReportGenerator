using System;
using System.Drawing;
using System.IO;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;

namespace MSCHReportGenerator;

class Program
{
    static void Main(string[] args)
    {
        // Устанавливаем контекст лицензии (для EPPlus 8+)
        ExcelPackage.License.SetNonCommercialPersonal("Magomedali Gajiev");

        // Создаем файл
        var filePath = "Аналитический_отчет_МСЧ.xlsx";
            
        using (var package = new ExcelPackage(new FileInfo(filePath)))
        {
            // 1. ЛИСТ: СВОДНАЯ ИНФОРМАЦИЯ
            var summarySheet = package.Workbook.Worksheets.Add("Сводная информация");
                
            // Заголовки
            summarySheet.Cells["A1"].Value = "Аналитический отчет МСЧ ООО «Газпром трансгаз Махачкала»";
            summarySheet.Cells["A1:D1"].Merge = true;
            summarySheet.Cells["A1"].Style.Font.Bold = true;
            summarySheet.Cells["A1"].Style.Font.Size = 14;
                
            summarySheet.Cells["A3"].Value = "Период: январь-октябрь 2023 года";
            summarySheet.Cells["A3:D3"].Merge = true;
                
            summarySheet.Cells["A5"].Value = "Ключевые показатели";
            summarySheet.Cells["A5:D5"].Merge = true;
            summarySheet.Cells["A5"].Style.Font.Bold = true;
                
            // Таблица показателей
            var summaryData = new[]
            {
                new[] { "Показатель", "Значение", "Единица", "Примечание" },
                new[] { "Фактические затраты за 10 мес", "71,2626", "млн руб", "" },
                new[] { "Среднемесячные затраты", "7,1263", "млн руб", "=71,2626/10" },
                new[] { "Фактические доходы за 10 мес", "38,0434", "млн руб", "" },
                new[] { "Прогноз доходов на ноябрь", "5,6", "млн руб", "" },
                new[] { "Прогноз доходов на декабрь", "5,4", "млн руб", "" },
                new[] { "Прогноз доходов за год", "49,0434", "млн руб", "=38,0434+5,6+5,4" },
                new[] { "Прибыль по КПД (прогноз)", "9,1806", "млн руб", "" }
            };
                
            for (int i = 0; i < summaryData.Length; i++)
            {
                for (int j = 0; j < summaryData[i].Length; j++)
                {
                    summarySheet.Cells[6 + i, 1 + j].Value = summaryData[i][j];
                    summarySheet.Cells[6 + i, 1 + j].Style.Border.BorderAround(OfficeOpenXml.Style.ExcelBorderStyle.Thin);
                }
            }
                
            // Стилизация
            summarySheet.Cells["A6:D6"].Style.Font.Bold = true;
            summarySheet.Cells["A6:D6"].Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
            summarySheet.Cells["A6:D6"].Style.Fill.BackgroundColor.SetColor(Color.LightGray);
                
            // Автоширина
            summarySheet.Cells[summarySheet.Dimension.Address].AutoFitColumns();

            // 2. ЛИСТ: СТРУКТУРА РАСХОДОВ
            var expensesSheet = package.Workbook.Worksheets.Add("Структура расходов");
                
            expensesSheet.Cells["A1"].Value = "Структура расходов за 10 месяцев (факт)";
            expensesSheet.Cells["A1:C1"].Merge = true;
            expensesSheet.Cells["A1"].Style.Font.Bold = true;
            expensesSheet.Cells["A1"].Style.Font.Size = 14;
                
            var expensesData = new[]
            {
                new[] { "Статья расходов", "Сумма, млн руб", "Доля, %" },
                new[] { "Оплата труда + взносы", "49,7346", "69,8" },
                new[] { "Амортизация", "11,3398", "15,9" },
                new[] { "Сырье и материалы", "4,1759", "5,9" },
                new[] { "Прочие услуги и работы", "4,0307", "5,7" },
                new[] { "ДТОиР", "0,8381", "1,2" },
                new[] { "Энергия и газ", "1,0886", "1,5" },
                new[] { "Итого", "71,2626", "100,0" }
            };
                
            for (int i = 0; i < expensesData.Length; i++)
            {
                for (int j = 0; j < expensesData[i].Length; j++)
                {
                    expensesSheet.Cells[3 + i, 1 + j].Value = expensesData[i][j];
                    expensesSheet.Cells[3 + i, 1 + j].Style.Border.BorderAround(OfficeOpenXml.Style.ExcelBorderStyle.Thin);
                }
            }
                
            // Круговая диаграмма структуры расходов
            var pieChart = expensesSheet.Drawings.AddChart("Расходы_диаграмма", eChartType.Pie) as ExcelPieChart;
            pieChart.SetPosition(3, 0, 5, 0);
            pieChart.SetSize(500, 400);
            pieChart.Title.Text = "Структура расходов МСЧ";
            pieChart.Legend.Position = eLegendPosition.Right;
                
            // Добавляем данные для диаграммы (без заголовка)
            var rangeLabel = expensesSheet.Cells["A4:A9"];
            var rangeValue = expensesSheet.Cells["C4:C9"];
            pieChart.Series.Add(rangeValue, rangeLabel);
                
            expensesSheet.Cells[expensesSheet.Dimension.Address].AutoFitColumns();

            // 3. ЛИСТ: ВЫПОЛНЕНИЕ ПЛАНА ПО ДОХОДАМ
            var incomeSheet = package.Workbook.Worksheets.Add("Выполнение плана");
                
            incomeSheet.Cells["A1"].Value = "Выполнение плана по доходам за 10 месяцев";
            incomeSheet.Cells["A1:E1"].Merge = true;
            incomeSheet.Cells["A1"].Style.Font.Bold = true;
            incomeSheet.Cells["A1"].Style.Font.Size = 14;
                
            var incomeData = new[]
            {
                new[] { "Источник доходов", "План, млн руб", "Факт, млн руб", "Отклонение", "% выполнения" },
                new[] { "ДМС", "33,3430", "35,7333", "+2,3903", "107,2" },
                new[] { "ОМС", "1,3890", "0,5052", "-0,8838", "36,4" },
                new[] { "Медосмотры", "1,8850", "1,1559", "-0,7291", "61,3" },
                new[] { "Сторонние ФЛ", "1,4600", "0,6491", "-0,8109", "44,5" },
                new[] { "Итого", "38,0770", "38,0434", "-0,0336", "99,9" }
            };
                
            for (int i = 0; i < incomeData.Length; i++)
            {
                for (int j = 0; j < incomeData[i].Length; j++)
                {
                    incomeSheet.Cells[3 + i, 1 + j].Value = incomeData[i][j];
                    incomeSheet.Cells[3 + i, 1 + j].Style.Border.BorderAround(OfficeOpenXml.Style.ExcelBorderStyle.Thin);
                }
            }
                
            // Гистограмма выполнения плана
            var barChart = incomeSheet.Drawings.AddChart("Доходы_диаграмма", eChartType.ColumnClustered) as ExcelBarChart;
            barChart.SetPosition(10, 0, 5, 0);
            barChart.SetSize(600, 400);
            barChart.Title.Text = "Выполнение плана по доходам";
            barChart.YAxis.Title.Text = "% выполнения";
                
            // Добавляем данные
            var labelRange = incomeSheet.Cells["A4:A7"];
            var valueRange = incomeSheet.Cells["E4:E7"];
            var series = barChart.Series.Add(valueRange, labelRange);
            series.Header = "% выполнения";
                
            incomeSheet.Cells[incomeSheet.Dimension.Address].AutoFitColumns();

            // 4. ЛИСТ: ПРОГНОЗ НА ГОД
            var forecastSheet = package.Workbook.Worksheets.Add("Прогноз на год");
                
            forecastSheet.Cells["A1"].Value = "Прогноз экономических показателей на 2023 год";
            forecastSheet.Cells["A1:B1"].Merge = true;
            forecastSheet.Cells["A1"].Style.Font.Bold = true;
            forecastSheet.Cells["A1"].Style.Font.Size = 14;
                
            var forecastData = new[]
            {
                new[] { "Показатель", "млн руб" },
                new[] { "Доходы (прогноз)", "49,04" },
                new[] { "Расходы (полные, прогноз)", "85,52" },
                new[] { "Прибыль/убыток (полные)", "-36,48" },
                new[] { "Расходы по КПД (прогноз)", "39,86" },
                new[] { "Прибыль по КПД", "9,18" }
            };
                
            for (int i = 0; i < forecastData.Length; i++)
            {
                for (int j = 0; j < forecastData[i].Length; j++)
                {
                    forecastSheet.Cells[3 + i, 1 + j].Value = forecastData[i][j];
                    forecastSheet.Cells[3 + i, 1 + j].Style.Border.BorderAround(OfficeOpenXml.Style.ExcelBorderStyle.Thin);
                }
            }
                
            // Комбинированная диаграмма
            var comboChart = forecastSheet.Drawings.AddChart("Прогноз_диаграмма", eChartType.ColumnClustered) as ExcelBarChart;
            comboChart.SetPosition(10, 0, 5, 0);
            comboChart.SetSize(600, 400);
            comboChart.Title.Text = "Прогноз годовых показателей";
                
            // Данные для диаграммы
            var forecastLabels = forecastSheet.Cells["A4:A8"];
            var forecastValues = forecastSheet.Cells["B4:B8"];
            var forecastSeries = comboChart.Series.Add(forecastValues, forecastLabels);
            forecastSeries.Header = "млн руб";
                
            // Добавляем условное форматирование для прибыли/убытка
            for (int i = 4; i <= 8; i++)
            {
                var cell = forecastSheet.Cells[i, 2];
                if (i == 5) // Расходы
                    cell.Style.Font.Color.SetColor(Color.Red);
                else if (i == 6) // Убыток
                    cell.Style.Font.Color.SetColor(Color.Red);
                else if (i == 8) // Прибыль по КПД
                    cell.Style.Font.Color.SetColor(Color.Green);
            }
                
            forecastSheet.Cells[forecastSheet.Dimension.Address].AutoFitColumns();

            // 5. ЛИСТ: ДЕТАЛИЗАЦИЯ РАСХОДОВ
            var detailsSheet = package.Workbook.Worksheets.Add("Детализация");
                
            detailsSheet.Cells["A1"].Value = "Детализированные расходы по статьям";
            detailsSheet.Cells["A1:D1"].Merge = true;
            detailsSheet.Cells["A1"].Style.Font.Bold = true;
            detailsSheet.Cells["A1"].Style.Font.Size = 14;
                
            // Основные статьи расходов из исходных данных
            var detailedExpenses = new[]
            {
                new[] { "Статья расходов", "План", "Факт", "Отклонение" },
                new[] { "Расходы на содержание ОНН, всего", "88,1496", "71,2626", "-16,8870" },
                new[] { "Сырье и материалы", "6,6027", "4,1759", "-2,4268" },
                new[] { "Расходы на оплату труда", "37,1964", "39,3130", "+2,1166" },
                new[] { "Страховые взносы", "9,9364", "10,4215", "+0,4851" },
                new[] { "Амортизация", "20,3042", "11,3398", "-8,9644" },
                new[] { "Прочие услуги и работы", "8,9404", "4,0307", "-4,9097" },
                new[] { "ДТОиР", "3,6769", "0,8381", "-2,8388" },
                new[] { "Аренда имущества", "0,1963", "0,0000", "-0,1963" },
                new[] { "Налоги", "0,0496", "0,0549", "+0,0053" }
            };
                
            for (int i = 0; i < detailedExpenses.Length; i++)
            {
                for (int j = 0; j < detailedExpenses[i].Length; j++)
                {
                    detailsSheet.Cells[3 + i, 1 + j].Value = detailedExpenses[i][j];
                    detailsSheet.Cells[3 + i, 1 + j].Style.Border.BorderAround(OfficeOpenXml.Style.ExcelBorderStyle.Thin);
                }
            }
                
            // Добавляем формулы для расчета отклонения в процентах
            detailsSheet.Cells["E3"].Value = "Отклонение, %";
            detailsSheet.Cells["E3"].Style.Font.Bold = true;
                
            for (int i = 4; i <= 12; i++)
            {
                detailsSheet.Cells[i, 5].Formula = $"=((C{i}-B{i})/B{i})*100";
                detailsSheet.Cells[i, 5].Style.Numberformat.Format = "0.0%";
                detailsSheet.Cells[i, 5].Style.Border.BorderAround(OfficeOpenXml.Style.ExcelBorderStyle.Thin);
            }
                
                
                
            detailsSheet.Cells[detailsSheet.Dimension.Address].AutoFitColumns();

            // Сохраняем файл
            package.Save();
                
            Console.WriteLine($"Файл успешно создан: {filePath}");
            Console.WriteLine("Путь к файлу: " + Path.GetFullPath(filePath));
        }
    }
}