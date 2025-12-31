using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ClosedXML.Excel;

class PeriodStats
{
    public int NpsTotalCount { get; private set; }
    public int NpsPromoters { get; private set; }
    public int NpsDetractors { get; private set; }

    public int SlTotalCount { get; private set; }
    public double SlSum { get; private set; }

    public void AddNps(double value)
    {
        // очакваме 0–10
        if (value < 0 || value > 10) return;

        NpsTotalCount++;

        if (value >= 9 && value <= 10)
            NpsPromoters++;
        else if (value >= 0 && value <= 6)
            NpsDetractors++;
        // 7–8 са неутрални – не ги броим отделно тук
    }

    public void AddSl(double value)
    {
        // очакваме 1–7
        if (value < 1 || value > 7) return;

        SlTotalCount++;
        SlSum += value;
    }

    public bool HasNps => NpsTotalCount > 0;
    public bool HasSl => SlTotalCount > 0;

    public double? NpsScore
    {
        get
        {
            if (!HasNps) return null;
            double total = NpsTotalCount;
            double shareProm = NpsPromoters / total;
            double shareDetr = NpsDetractors / total;
            return (shareProm - shareDetr) * 100.0;
        }
    }

    public double? SlScore
    {
        get
        {
            if (!HasSl) return null;
            return SlSum / SlTotalCount;
        }
    }
}

class AgentResult
{
    public string AgentName { get; set; } = "";
    public PeriodStats Current { get; set; } = new PeriodStats();
    public PeriodStats Previous { get; set; } = new PeriodStats();
}

class Program
{
    static void Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;

        Console.WriteLine("=== NPS & SL калкулатор от Excel ===\n");

        //Console.Write("Въведи път до Excel файла (.xlsx): ");
        string path = "C:\\Users\\Windows 10\\Desktop\\Данни - Анонимизирани оценки\\Данни - оценки на агенти\\NPS results 5.xlsx";

        if (!File.Exists(path))
        {
            Console.WriteLine("❌ Файлът не съществува. Проверѝ пътя.");
            return;
        }

        Console.WriteLine("\nМоля, въведи датите в формат ден.месец.година (напр. 05.12.2024).");
        DateTime startDate = ReadDateFromConsole("Начална дата (от): ");
        DateTime endDate = ReadDateFromConsole("Крайна дата (до): ");

        if (endDate < startDate)
        {
            Console.WriteLine("\n⚠ Крайната дата е преди началната. Разменям ги автоматично.");
            var tmp = startDate;
            startDate = endDate;
            endDate = tmp;
        }

        // Дължина на периода (в дни, включително и двете дати)
        int days = (int)(endDate.Date - startDate.Date).TotalDays + 1;

        // Предишен период със същата дължина, непосредствено преди текущия
        DateTime prevEndDate = startDate.AddDays(-1);
        DateTime prevStartDate = prevEndDate.AddDays(-days + 1);

        Console.WriteLine();
        Console.WriteLine($"Текущ период:  {startDate:dd.MM.yyyy} – {endDate:dd.MM.yyyy}");
        Console.WriteLine($"Предишен период: {prevStartDate:dd.MM.yyyy} – {prevEndDate:dd.MM.yyyy}");

        try
        {
            var results = CalculateForAllSheets(
                path,
                startDate.Date, endDate.Date,
                prevStartDate.Date, prevEndDate.Date
            );

            if (results.Count == 0)
            {
                Console.WriteLine("\n❌ Не бяха намерени данни в нито един лист.");
                return;
            }

            // Сортиране:
            // 1) първо тези, които имат NPS в текущия период
            // 2) сред тях – по NPS низходящо
            var ordered = results
                .OrderByDescending(r => r.Current.HasNps) // true > false
                .ThenByDescending(r => r.Current.NpsScore ?? double.MinValue)
                .ToList();

            Console.WriteLine("\n=== Резултати по агенти (сортирани по NPS за текущия период) ===\n");

            int index = 1;
            foreach (var r in ordered)
            {
                Console.WriteLine($"{index}. Агент / лист: {r.AgentName}");

                // Текущ период
                Console.WriteLine("   Текущ период:");
                PrintPeriodStats(r.Current, "     ", "за избрания период");

                // Предишен период
                Console.WriteLine("   Предишен период:");
                PrintPeriodStats(r.Previous, "     ", "за предишния период");

                Console.WriteLine();
                index++;
            }

            Console.WriteLine("Натисни Enter за изход...");
            Console.ReadLine();
        }
        catch (Exception ex)
        {
            Console.WriteLine("\n❌ Възникна грешка:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <summary>
    /// Чете дата от конзолата във формат dd.MM.yyyy (български).
    /// Повтаря, докато не се въведе валидна дата.
    /// </summary>
    static DateTime ReadDateFromConsole(string prompt)
    {
        var bg = new CultureInfo("bg-BG");
        string[] formats = { "d.M.yyyy", "dd.MM.yyyy", "d.MM.yyyy", "dd.M.yyyy" };

        while (true)
        {
            Console.Write(prompt);
            string? input = Console.ReadLine();

            if (DateTime.TryParseExact(
                    input ?? "",
                    formats,
                    bg,
                    DateTimeStyles.None,
                    out DateTime date))
            {
                return date.Date;
            }

            Console.WriteLine("  Невалиден формат на дата. Моля, използвай формат ден.месец.година, напр. 05.03.2025.");
        }
    }

    /// <summary>
    /// Пресмята резултатите за всички листове (агенти).
    /// </summary>
    static List<AgentResult> CalculateForAllSheets(
        string filePath,
        DateTime currentStart, DateTime currentEnd,
        DateTime prevStart, DateTime prevEnd)
    {
        var agents = new List<AgentResult>();

        using (var workbook = new XLWorkbook(filePath))
        {
            foreach (var worksheet in workbook.Worksheets)
            {
                var agent = new AgentResult
                {
                    AgentName = worksheet.Name
                };

                // Намираме индексите на колоните по заглавия в първия ред
                var headerRow = worksheet.Row(1);
                if (headerRow.IsEmpty())
                    continue;

                int lastHeaderCol = headerRow.LastCellUsed().Address.ColumnNumber;

                int dateColIndex = -1;
                int npsColIndex = -1;
                int slColIndex = -1;

                for (int col = 1; col <= lastHeaderCol; col++)
                {
                    string header = headerRow.Cell(col).GetString().Trim();

                    if (header.Equals("Дата", StringComparison.OrdinalIgnoreCase))
                        dateColIndex = col;
                    else if (header.Equals("Резултат NPS", StringComparison.OrdinalIgnoreCase))
                        npsColIndex = col;
                    else if (header.Equals("Резултат LS", StringComparison.OrdinalIgnoreCase) ||
                             header.Equals("Резултат SL", StringComparison.OrdinalIgnoreCase))
                        slColIndex = col;
                }

                if (dateColIndex == -1)
                {
                    // няма колона "Дата" – прескачаме този лист
                    continue;
                }

                int lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 1;
                var bg = new CultureInfo("bg-BG");
                string[] dateFormats = { "d.M.yyyy", "dd.MM.yyyy", "d.MM.yyyy", "dd.M.yyyy" };

                for (int row = 2; row <= lastRow; row++)
                {
                    var rowObj = worksheet.Row(row);
                    var dateCell = rowObj.Cell(dateColIndex);

                    if (dateCell.IsEmpty())
                        continue;

                    DateTime? rowDate = TryGetDate(dateCell, bg, dateFormats);
                    if (!rowDate.HasValue)
                        continue;

                    DateTime d = rowDate.Value.Date;

                    bool inCurrent = d >= currentStart && d <= currentEnd;
                    bool inPrevious = d >= prevStart && d <= prevEnd;

                    if (!inCurrent && !inPrevious)
                        continue;

                    // NPS
                    if (npsColIndex != -1)
                    {
                        var npsCell = rowObj.Cell(npsColIndex);
                        if (!npsCell.IsEmpty())
                        {
                            if (TryGetDouble(npsCell, out double npsValue))
                            {
                                if (inCurrent)
                                    agent.Current.AddNps(npsValue);
                                else if (inPrevious)
                                    agent.Previous.AddNps(npsValue);
                            }
                        }
                    }

                    // SL
                    if (slColIndex != -1)
                    {
                        var slCell = rowObj.Cell(slColIndex);
                        if (!slCell.IsEmpty())
                        {
                            if (TryGetDouble(slCell, out double slValue))
                            {
                                if (inCurrent)
                                    agent.Current.AddSl(slValue);
                                else if (inPrevious)
                                    agent.Previous.AddSl(slValue);
                            }
                        }
                    }
                }

                // Добавяме агента, дори да няма оценки – логично е да го виждаме в списъка
                agents.Add(agent);
            }
        }

        return agents;
    }

    /// <summary>
    /// Опитва да прочете дата от клетка (като дата или текст).
    /// </summary>
    static DateTime? TryGetDate(IXLCell cell, CultureInfo culture, string[] formats)
    {
        // Ако е реална дата в Excel
        if (cell.DataType == XLDataType.DateTime)
        {
            return cell.GetDateTime().Date;
        }

        // Ако е число, което Excel интерпретира като дата
        if (cell.DataType == XLDataType.Number)
        {
            // Пробваме да го вземем като DateTime, ако е форматирано така
            if (cell.TryGetValue<DateTime>(out var dt))
                return dt.Date;
        }

        // Иначе – като текст
        string text = cell.GetString().Trim();
        if (DateTime.TryParseExact(text, formats, culture, DateTimeStyles.None, out DateTime parsed))
        {
            return parsed.Date;
        }

        return null;
    }

    /// <summary>
    /// Опитва да прочете double от клетка (без значение дали е текст или число).
    /// </summary>
    static bool TryGetDouble(IXLCell cell, out double value)
    {
        // директно число
        if (cell.DataType == XLDataType.Number)
        {
            value = cell.GetDouble();
            return true;
        }

        // текст, но да е число
        string text = cell.GetString().Trim().Replace(',', '.');

        if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out value))
            return true;

        // проба и с текущата култура (ако някой е писал с , като десетичен разделител)
        if (double.TryParse(text, NumberStyles.Any, CultureInfo.CurrentCulture, out value))
            return true;

        value = 0;
        return false;
    }

    /// <summary>
    /// Печат на статистика за период (NPS + SL) с човешки текст.
    /// </summary>
    static void PrintPeriodStats(PeriodStats stats, string indent, string periodLabelBulgarian)
    {
        if (!stats.HasNps && !stats.HasSl)
        {
            Console.WriteLine($"{indent}няма оценки {periodLabelBulgarian}");
            return;
        }

        if (stats.HasNps)
        {
            Console.WriteLine($"{indent}NPS: {stats.NpsScore:0.0} (от {stats.NpsTotalCount} оценки)");
        }
        else
        {
            Console.WriteLine($"{indent}NPS: няма оценки {periodLabelBulgarian}");
        }

        if (stats.HasSl)
        {
            Console.WriteLine($"{indent}SL (Love Score): {stats.SlScore:0.00} (от {stats.SlTotalCount} оценки)");
        }
        else
        {
            Console.WriteLine($"{indent}SL (Love Score): няма оценки {periodLabelBulgarian}");
        }
    }
}
