using System.Drawing;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using QRCoder;
using StorageRentalApp.Models;

namespace StorageRentalApp.Services;

public class ExcelReportService
{
    // ОТЧЁТ № 1 (Сложный): Электронная квитанция об аренде ячейки
    public byte[] GenerateRentalReceipt(RentalSession session)
    {
        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add($"Квитанция #{session.Id}");

        ws.Cells.Style.Font.Name = "Calibri";
        ws.Cells.Style.Font.Size = 11;

        ws.Column(1).Width = 6;
        ws.Column(2).Width = 30;
        ws.Column(3).Width = 26;
        ws.Column(4).Width = 18;
        ws.Column(5).Width = 18;

        ws.Cells["A1:E1"].Merge = true;
        ws.Cells["A1"].Value = $"КВИТАНЦИЯ ОБ АРЕНДЕ ЯЧЕЙКИ ХРАНЕНИЯ № {session.Id}";
        ws.Cells["A1"].Style.Font.Size = 14;
        ws.Cells["A1"].Style.Font.Bold = true;
        ws.Cells["A1"].Style.Font.Color.SetColor(Color.White);
        ws.Cells["A1"].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells["A1"].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(29, 78, 216));
        ws.Cells["A1"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Cells["A1"].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
        ws.Row(1).Height = 30;

        ws.Cells["A2:E2"].Merge = true;
        ws.Cells["A2"].Value = $"Сформировано: {DateTime.Now:dd.MM.yyyy HH:mm} | Статус заказа: {session.Status}";
        ws.Cells["A2"].Style.Font.Italic = true;
        ws.Cells["A2"].Style.Font.Size = 10;
        ws.Cells["A2"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Row(2).Height = 20;

        int row = 4;
        AddSectionHeader(ws, row, 5, "1. Сведения о заказе и назначенной ячейке");
        row++;

        string dimensions = session.Cell?.CellType != null
            ? $"{session.Cell.CellType.Name} ({session.Cell.CellType.Height / 10}×{session.Cell.CellType.Width / 10}×{session.Cell.CellType.Depth / 10} см)"
            : "-";

        AddInfoRow(ws, row++, "Телефон арендатора", session.Renter?.PhoneNumber ?? "-");
        AddInfoRow(ws, row++, "Зал ожидания", session.Cell?.WaitingHall ?? "-");
        AddInfoRow(ws, row++, "Шкаф / Ячейка", $"Шкаф {session.Cell?.LockerNumber ?? "-"}, Ячейка № {session.Cell?.CellNumber ?? "-"}");
        AddInfoRow(ws, row++, "Типоразмер ячейки", dimensions);
        AddInfoRow(ws, row++, "Время начала", session.StartTime.ToString("dd.MM.yyyy HH:mm"));
        AddInfoRow(ws, row++, "Плановое окончание", session.PlannedEndTime.ToString("dd.MM.yyyy HH:mm"));

        row++;
        AddSectionHeader(ws, row, 5, "2. Расчёт стоимости по тарифной сетке");
        row++;

        var totalMinutes = (session.PlannedEndTime - session.StartTime).TotalMinutes;
        int hours = Math.Max(1, (int)Math.Ceiling(totalMinutes / 60.0));
        decimal baseRate = session.Cell?.CellType?.BaseHourlyRate ?? 0m;
        var (multiplier, tariffName) = GetTariffParams(hours);

        int baseRateRow = row;
        AddNumericRow(ws, row++, "Базовая ставка (₽/час)", baseRate, "#,##0.00 \"₽\"");

        int multRow = row;
        ws.Cells[row, 1, row, 2].Merge = true;
        ws.Cells[row, 1].Value = "Применённый тариф / коэффициент";
        ws.Cells[row, 1].Style.Font.Bold = true;
        ws.Cells[row, 3, row, 4].Merge = true;
        ws.Cells[row, 3].Value = tariffName;
        ws.Cells[row, 5].Value = multiplier;
        ws.Cells[row, 5].Style.Numberformat.Format = "0%";
        ws.Cells[row, 5].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
        ApplyRowBorders(ws, row, 1, 5);
        row++;

        int effectiveRateRow = row;
        ws.Cells[row, 1, row, 2].Merge = true;
        ws.Cells[row, 1].Value = "Ставка с учётом скидки (₽/час)";
        ws.Cells[row, 1].Style.Font.Bold = true;
        ws.Cells[row, 3, row, 5].Merge = true;
        ws.Cells[row, 3].Formula = $"ROUND(C{baseRateRow}*E{multRow}, 2)";
        ws.Cells[row, 3].Style.Numberformat.Format = "#,##0.00 \"₽\"";
        ws.Cells[row, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
        ApplyRowBorders(ws, row, 1, 5);
        row++;

        int hoursRow = row;
        AddNumericRow(ws, row++, "Срок хранения (часов)", hours, "0 \"ч\"");

        ws.Cells[row, 1, row, 2].Merge = true;
        ws.Cells[row, 1].Value = "ИТОГО К ОПЛАТЕ (₽)";
        ws.Cells[row, 1].Style.Font.Bold = true;
        ws.Cells[row, 3, row, 5].Merge = true;
        ws.Cells[row, 3].Formula = $"ROUND(C{effectiveRateRow}*C{hoursRow}, 2)";
        ws.Cells[row, 3].Style.Font.Bold = true;
        ws.Cells[row, 3].Style.Numberformat.Format = "#,##0.00 \"₽\"";
        ws.Cells[row, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
        ws.Cells[row, 1, row, 5].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells[row, 1, row, 5].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(239, 246, 255));
        ApplyRowBorders(ws, row, 1, 5);
        row++;

        row++;
        AddSectionHeader(ws, row, 5, "3. Платёжные транзакции");
        row++;

        string[] payHeaders = { "№", "Дата и время", "Тип операции", "Статус", "Сумма (₽)" };
        StyleTableHeaders(ws, row, payHeaders);
        row++;

        int firstPayRow = row;
        if (session.Payments.Any())
        {
            int index = 1;
            foreach (var p in session.Payments)
            {
                ws.Cells[row, 1].Value = index++;
                ws.Cells[row, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 2].Value = p.PaymentDateTime.ToString("dd.MM.yyyy HH:mm");
                ws.Cells[row, 3].Value = p.OperationType;
                ws.Cells[row, 4].Value = p.TransactionStatus;
                ws.Cells[row, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 5].Value = p.Amount;
                ws.Cells[row, 5].Style.Numberformat.Format = "#,##0.00 \"₽\"";
                ApplyRowBorders(ws, row, 1, 5);
                row++;
            }
        }
        else
        {
            ws.Cells[row, 1, row, 4].Merge = true;
            ws.Cells[row, 1].Value = "Оплата ещё не проведена";
            ws.Cells[row, 1].Style.Font.Italic = true;
            ws.Cells[row, 5].Value = 0m;
            ws.Cells[row, 5].Style.Numberformat.Format = "#,##0.00 \"₽\"";
            ApplyRowBorders(ws, row, 1, 5);
            row++;
        }
        int lastPayRow = row - 1;

        ws.Cells[row, 1, row, 4].Merge = true;
        ws.Cells[row, 1].Value = "Всего оплачено (₽):";
        ws.Cells[row, 1].Style.Font.Bold = true;
        ws.Cells[row, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
        ws.Cells[row, 5].Formula = $"SUM(E{firstPayRow}:E{lastPayRow})";
        ws.Cells[row, 5].Style.Font.Bold = true;
        ws.Cells[row, 5].Style.Numberformat.Format = "#,##0.00 \"₽\"";
        ApplyRowBorders(ws, row, 1, 5);
        row++;

        row++;
        AddSectionHeader(ws, row, 5, "4. Электронный чек и доступ к ячейке");
        row++;

        if (session.AccessReceipt != null)
        {
            AddInfoRow(ws, row++, "Токен доступа (QR)", session.AccessReceipt.QrToken);
            AddInfoRow(ws, row++, "Чек выдан", session.AccessReceipt.IssuedAt.ToString("dd.MM.yyyy HH:mm"));
            AddInfoRow(ws, row++, "Действует до", session.AccessReceipt.ExpiresAt.ToString("dd.MM.yyyy HH:mm"));

            var qrPayload = $"RECEIPT:{session.AccessReceipt.QrToken}|CELL:{session.Cell?.CellNumber}|UNTIL:{session.PlannedEndTime:yyyy-MM-dd HH:mm}";
            using var qrGenerator = new QRCodeGenerator();
            using var qrData = qrGenerator.CreateQrCode(qrPayload, QRCodeGenerator.ECCLevel.Q);
            using var qrCode = new PngByteQRCode(qrData);
            byte[] qrBytes = qrCode.GetGraphic(8);

            using var qrStream = new MemoryStream(qrBytes);
            var picture = ws.Drawings.AddPicture($"QR_{session.Id}", qrStream);
            picture.SetPosition(row, 5, 1, 10);
            picture.SetSize(140, 140);
        }
        else
        {
            ws.Cells[row, 1, row, 5].Merge = true;
            ws.Cells[row, 1].Value = "Электронный чек с QR-кодом формируется после успешной оплаты.";
            ws.Cells[row, 1].Style.Font.Italic = true;
            ApplyRowBorders(ws, row, 1, 5);
        }

        package.Workbook.Calculate();
        return package.GetAsByteArray();
    }

    // ОТЧЁТ № 2 (Простой, из одной таблицы cells): Реестр фонда ячеек хранения
    public byte[] GenerateCellsDirectoryReport(List<Cell> cells)
    {
        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add("Справочник ячеек");

        ws.Cells.Style.Font.Name = "Calibri";
        ws.Cells.Style.Font.Size = 11;

        ws.Column(1).Width = 10; // Код (Id)
        ws.Column(2).Width = 24; // Зал ожидания
        ws.Column(3).Width = 16; // Номер шкафа
        ws.Column(4).Width = 16; // Номер ячейки
        ws.Column(5).Width = 18; // Код типоразмера
        ws.Column(6).Width = 18; // Статус

        ws.Cells["A1:F1"].Merge = true;
        ws.Cells["A1"].Value = "СПРАВОЧНИК ЯЧЕЕК ХРАНЕНИЯ (ТАБЛИЦА CELLS)";
        ws.Cells["A1"].Style.Font.Size = 14;
        ws.Cells["A1"].Style.Font.Bold = true;
        ws.Cells["A1"].Style.Font.Color.SetColor(Color.White);
        ws.Cells["A1"].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells["A1"].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(29, 78, 216));
        ws.Cells["A1"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Cells["A1"].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
        ws.Row(1).Height = 30;

        ws.Cells["A2:F2"].Merge = true;
        ws.Cells["A2"].Value = $"Дата выгрузки: {DateTime.Now:dd.MM.yyyy HH:mm}";
        ws.Cells["A2"].Style.Font.Italic = true;
        ws.Cells["A2"].Style.Font.Size = 10;
        ws.Cells["A2"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Row(2).Height = 20;

        int row = 4;
        string[] headers = { "Код (Id)", "Зал ожидания", "Номер шкафа", "Номер ячейки", "Код типа", "Статус" };
        StyleTableHeaders(ws, row, headers);
        row++;

        int firstRow = row;
        foreach (var c in cells)
        {
            ws.Cells[row, 1].Value = c.Id;
            ws.Cells[row, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            ws.Cells[row, 2].Value = c.WaitingHall;
            ws.Cells[row, 3].Value = c.LockerNumber;
            ws.Cells[row, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            ws.Cells[row, 4].Value = c.CellNumber;
            ws.Cells[row, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            ws.Cells[row, 5].Value = c.CellTypeId;
            ws.Cells[row, 5].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            ws.Cells[row, 6].Value = c.Status;
            ws.Cells[row, 6].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            ApplyRowBorders(ws, row, 1, 6);
            row++;
        }
        int lastRow = Math.Max(firstRow, row - 1);

        ws.Cells[row, 1, row, 5].Merge = true;
        ws.Cells[row, 1].Value = "Всего ячеек в справочнике:";
        ws.Cells[row, 1].Style.Font.Bold = true;
        ws.Cells[row, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
        ws.Cells[row, 6].Formula = cells.Any() ? $"COUNTA(A{firstRow}:A{lastRow})" : "0";
        ws.Cells[row, 6].Style.Font.Bold = true;
        ws.Cells[row, 6].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Cells[row, 1, row, 6].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells[row, 1, row, 6].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(239, 246, 255));
        ApplyRowBorders(ws, row, 1, 6);

        package.Workbook.Calculate();
        return package.GetAsByteArray();
    }

    // ОТЧЁТ № 3 (Сложный, с группированием и суммированием за период)
    public byte[] GeneratePeriodSummaryReport(
        List<RentalSession> sessions,
        List<CellType> cellTypes,
        DateTime dateFrom,
        DateTime dateTo)
    {
        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add("Сводный отчёт");

        ws.Cells.Style.Font.Name = "Calibri";
        ws.Cells.Style.Font.Size = 11;

        ws.Column(1).Width = 24;
        ws.Column(2).Width = 20;
        ws.Column(3).Width = 22;
        ws.Column(4).Width = 18;
        ws.Column(5).Width = 20;
        ws.Column(6).Width = 18;

        ws.Cells["A1:F1"].Merge = true;
        ws.Cells["A1"].Value = $"СВОДНЫЙ ОТЧЁТ ПО АРЕНДАМ И ВЫРУЧКЕ ЗА ПЕРИОД ({dateFrom:dd.MM.yyyy} – {dateTo:dd.MM.yyyy})";
        ws.Cells["A1"].Style.Font.Size = 13;
        ws.Cells["A1"].Style.Font.Bold = true;
        ws.Cells["A1"].Style.Font.Color.SetColor(Color.White);
        ws.Cells["A1"].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells["A1"].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(29, 78, 216));
        ws.Cells["A1"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Cells["A1"].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
        ws.Row(1).Height = 30;

        var validSessions = sessions.Where(s => s.Status != "Отменена").ToList();
        int cancelledCount = sessions.Count(s => s.Status == "Отменена");

        ws.Cells["A2:F2"].Merge = true;
        ws.Cells["A2"].Value = $"Сформировано: {DateTime.Now:dd.MM.yyyy HH:mm} | Учтено заказов: {validSessions.Count} | Отменено: {cancelledCount}";
        ws.Cells["A2"].Style.Font.Italic = true;
        ws.Cells["A2"].Style.Font.Size = 10;
        ws.Cells["A2"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Row(2).Height = 20;

        // Раздел 1. Группировка по типоразмерам ячеек
        int row = 4;
        AddSectionHeader(ws, row, 6, "1. Группировка по типоразмерам ячеек (S, M, L, XL)");
        row++;

        string[] typeHeaders = { "Типоразмер", "Базовая ставка", "Кол-во аренд", "Часов всего", "Выручка (₽)", "Доля (%)" };
        StyleTableHeaders(ws, row, typeHeaders);
        row++;

        int typeStartRow = row;
        int typeTotalRow = row + cellTypes.Count;

        foreach (var ct in cellTypes)
        {
            var group = validSessions.Where(s => s.Cell?.CellTypeId == ct.Id).ToList();
            int totalHours = group.Sum(s => Math.Max(1, (int)Math.Ceiling((s.PlannedEndTime - s.StartTime).TotalMinutes / 60.0)));
            decimal revenue = group.Sum(s => s.TotalCost);

            ws.Cells[row, 1].Value = $"{ct.Name} ({ct.Height / 10}×{ct.Width / 10}×{ct.Depth / 10} см)";
            ws.Cells[row, 1].Style.Font.Bold = true;
            ws.Cells[row, 2].Value = ct.BaseHourlyRate;
            ws.Cells[row, 2].Style.Numberformat.Format = "#,##0.00 \"₽\"";
            ws.Cells[row, 3].Value = group.Count;
            ws.Cells[row, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            ws.Cells[row, 4].Value = totalHours;
            ws.Cells[row, 4].Style.Numberformat.Format = "0 \"ч\"";
            ws.Cells[row, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            ws.Cells[row, 5].Value = revenue;
            ws.Cells[row, 5].Style.Numberformat.Format = "#,##0.00 \"₽\"";
            ws.Cells[row, 6].Formula = $"IF(E{typeTotalRow}>0, E{row}/E{typeTotalRow}, 0)";
            ws.Cells[row, 6].Style.Numberformat.Format = "0.0%";
            ws.Cells[row, 6].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
            ApplyRowBorders(ws, row, 1, 6);
            row++;
        }
        int typeLastRow = row - 1;

        ws.Cells[row, 1, row, 2].Merge = true;
        ws.Cells[row, 1].Value = "ИТОГО ПО ТИПОРАЗМЕРАМ:";
        ws.Cells[row, 1].Style.Font.Bold = true;
        ws.Cells[row, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
        ws.Cells[row, 3].Formula = $"SUM(C{typeStartRow}:C{typeLastRow})";
        ws.Cells[row, 3].Style.Font.Bold = true;
        ws.Cells[row, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Cells[row, 4].Formula = $"SUM(D{typeStartRow}:D{typeLastRow})";
        ws.Cells[row, 4].Style.Font.Bold = true;
        ws.Cells[row, 4].Style.Numberformat.Format = "0 \"ч\"";
        ws.Cells[row, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Cells[row, 5].Formula = $"SUM(E{typeStartRow}:E{typeLastRow})";
        ws.Cells[row, 5].Style.Font.Bold = true;
        ws.Cells[row, 5].Style.Numberformat.Format = "#,##0.00 \"₽\"";
        ws.Cells[row, 6].Formula = $"SUM(F{typeStartRow}:F{typeLastRow})";
        ws.Cells[row, 6].Style.Font.Bold = true;
        ws.Cells[row, 6].Style.Numberformat.Format = "0.0%";
        ws.Cells[row, 6].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
        ws.Cells[row, 1, row, 6].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells[row, 1, row, 6].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(239, 246, 255));
        ApplyRowBorders(ws, row, 1, 6);
        row++;

        // Раздел 2. Группировка по залам ожидания
        row++;
        AddSectionHeader(ws, row, 6, "2. Группировка по залам ожидания");
        row++;

        string[] hallHeaders = { "Зал ожидания", "Всего заказов", "Активных / Бронь", "Завершённых", "Выручка (₽)", "Средний чек (₽)" };
        StyleTableHeaders(ws, row, hallHeaders);
        row++;

        var hallGroups = validSessions
            .GroupBy(s => s.Cell?.WaitingHall ?? "Не указан")
            .OrderBy(g => g.Key)
            .ToList();

        int hallStartRow = row;
        if (hallGroups.Any())
        {
            foreach (var g in hallGroups)
            {
                int activeCnt = g.Count(s => s.Status is "Активна" or "Бронь 10 мин");
                int finishedCnt = g.Count(s => s.Status == "Завершена");
                decimal hallRev = g.Sum(s => s.TotalCost);

                ws.Cells[row, 1].Value = g.Key;
                ws.Cells[row, 1].Style.Font.Bold = true;
                ws.Cells[row, 2].Value = g.Count();
                ws.Cells[row, 2].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 3].Value = activeCnt;
                ws.Cells[row, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 4].Value = finishedCnt;
                ws.Cells[row, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 5].Value = hallRev;
                ws.Cells[row, 5].Style.Numberformat.Format = "#,##0.00 \"₽\"";
                ws.Cells[row, 6].Formula = $"IF(B{row}>0, E{row}/B{row}, 0)";
                ws.Cells[row, 6].Style.Numberformat.Format = "#,##0.00 \"₽\"";
                ApplyRowBorders(ws, row, 1, 6);
                row++;
            }
        }
        else
        {
            ws.Cells[row, 1].Value = "За выбранный период данных нет";
            ws.Cells[row, 2].Value = 0;
            ws.Cells[row, 3].Value = 0;
            ws.Cells[row, 4].Value = 0;
            ws.Cells[row, 5].Value = 0m;
            ws.Cells[row, 5].Style.Numberformat.Format = "#,##0.00 \"₽\"";
            ws.Cells[row, 6].Value = 0m;
            ws.Cells[row, 6].Style.Numberformat.Format = "#,##0.00 \"₽\"";
            ApplyRowBorders(ws, row, 1, 6);
            row++;
        }
        int hallLastRow = row - 1;

        ws.Cells[row, 1].Value = "ИТОГО ПО ЗАЛАМ:";
        ws.Cells[row, 1].Style.Font.Bold = true;
        ws.Cells[row, 2].Formula = $"SUM(B{hallStartRow}:B{hallLastRow})";
        ws.Cells[row, 2].Style.Font.Bold = true;
        ws.Cells[row, 2].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Cells[row, 3].Formula = $"SUM(C{hallStartRow}:C{hallLastRow})";
        ws.Cells[row, 3].Style.Font.Bold = true;
        ws.Cells[row, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Cells[row, 4].Formula = $"SUM(D{hallStartRow}:D{hallLastRow})";
        ws.Cells[row, 4].Style.Font.Bold = true;
        ws.Cells[row, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        ws.Cells[row, 5].Formula = $"SUM(E{hallStartRow}:E{hallLastRow})";
        ws.Cells[row, 5].Style.Font.Bold = true;
        ws.Cells[row, 5].Style.Numberformat.Format = "#,##0.00 \"₽\"";
        ws.Cells[row, 6].Formula = $"IF(B{row}>0, E{row}/B{row}, 0)";
        ws.Cells[row, 6].Style.Font.Bold = true;
        ws.Cells[row, 6].Style.Numberformat.Format = "#,##0.00 \"₽\"";
        ws.Cells[row, 1, row, 6].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells[row, 1, row, 6].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(239, 246, 255));
        ApplyRowBorders(ws, row, 1, 6);
        row++;

        // Раздел 3. Детализация сессий за период
        row++;
        AddSectionHeader(ws, row, 6, "3. Детализация сессий аренды за период");
        row++;

        string[] detHeaders = { "№ сессии", "Телефон арендатора", "Зал / Ячейка (Тип)", "Дата и время начала", "Статус", "Стоимость (₽)" };
        StyleTableHeaders(ws, row, detHeaders);
        row++;

        int detStartRow = row;
        if (validSessions.Any())
        {
            foreach (var s in validSessions.OrderBy(x => x.StartTime))
            {
                ws.Cells[row, 1].Value = s.Id;
                ws.Cells[row, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 2].Value = s.Renter?.PhoneNumber ?? "-";
                ws.Cells[row, 3].Value = $"{s.Cell?.WaitingHall}, № {s.Cell?.CellNumber} ({s.Cell?.CellType?.Name})";
                ws.Cells[row, 4].Value = s.StartTime.ToString("dd.MM.yyyy HH:mm");
                ws.Cells[row, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 5].Value = s.Status;
                ws.Cells[row, 5].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 6].Value = s.TotalCost;
                ws.Cells[row, 6].Style.Numberformat.Format = "#,##0.00 \"₽\"";
                ApplyRowBorders(ws, row, 1, 6);
                row++;
            }
        }
        else
        {
            ws.Cells[row, 1, row, 5].Merge = true;
            ws.Cells[row, 1].Value = "Сессии за указанный период отсутствуют";
            ws.Cells[row, 6].Value = 0m;
            ws.Cells[row, 6].Style.Numberformat.Format = "#,##0.00 \"₽\"";
            ApplyRowBorders(ws, row, 1, 6);
            row++;
        }
        int detLastRow = row - 1;

        ws.Cells[row, 1, row, 5].Merge = true;
        ws.Cells[row, 1].Value = "ИТОГО ВЫРУЧКА ЗА ПЕРИОД (₽):";
        ws.Cells[row, 1].Style.Font.Bold = true;
        ws.Cells[row, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
        ws.Cells[row, 6].Formula = $"SUM(F{detStartRow}:F{detLastRow})";
        ws.Cells[row, 6].Style.Font.Bold = true;
        ws.Cells[row, 6].Style.Numberformat.Format = "#,##0.00 \"₽\"";
        ws.Cells[row, 1, row, 6].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells[row, 1, row, 6].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(239, 246, 255));
        ApplyRowBorders(ws, row, 1, 6);

        package.Workbook.Calculate();
        return package.GetAsByteArray();
    }

    private static (decimal Multiplier, string TariffName) GetTariffParams(int hours)
    {
        if (hours <= 2) return (1.00m, "Базовый (1–2 ч)");
        if (hours <= 5) return (0.90m, "Стандарт (3–5 ч, скидка 10%)");
        if (hours <= 11) return (0.80m, "Длительный (6–11 ч, скидка 20%)");
        return (0.60m, "Полусуточный / суточный (12–24 ч, скидка 40%)");
    }

    private static void AddSectionHeader(ExcelWorksheet ws, int row, int colCount, string title)
    {
        ws.Cells[row, 1, row, colCount].Merge = true;
        ws.Cells[row, 1].Value = title;
        ws.Cells[row, 1].Style.Font.Bold = true;
        ws.Cells[row, 1].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells[row, 1].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(219, 234, 254));
        ApplyRowBorders(ws, row, 1, colCount);
        ws.Row(row).Height = 22;
    }

    private static void StyleTableHeaders(ExcelWorksheet ws, int row, string[] headers)
    {
        for (int col = 1; col <= headers.Length; col++)
        {
            ws.Cells[row, col].Value = headers[col - 1];
            ws.Cells[row, col].Style.Font.Bold = true;
            ws.Cells[row, col].Style.Fill.PatternType = ExcelFillStyle.Solid;
            ws.Cells[row, col].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(241, 245, 249));
            ws.Cells[row, col].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        }
        ApplyRowBorders(ws, row, 1, headers.Length);
    }

    private static void AddInfoRow(ExcelWorksheet ws, int row, string label, string value)
    {
        ws.Cells[row, 1, row, 2].Merge = true;
        ws.Cells[row, 1].Value = label;
        ws.Cells[row, 1].Style.Font.Bold = true;

        ws.Cells[row, 3, row, 5].Merge = true;
        ws.Cells[row, 3].Value = value;
        ws.Cells[row, 3].Style.Numberformat.Format = "@";
        ApplyRowBorders(ws, row, 1, 5);
    }

    private static void AddNumericRow(ExcelWorksheet ws, int row, string label, decimal value, string format)
    {
        ws.Cells[row, 1, row, 2].Merge = true;
        ws.Cells[row, 1].Value = label;
        ws.Cells[row, 1].Style.Font.Bold = true;

        ws.Cells[row, 3, row, 5].Merge = true;
        ws.Cells[row, 3].Value = value;
        ws.Cells[row, 3].Style.Numberformat.Format = format;
        ws.Cells[row, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
        ApplyRowBorders(ws, row, 1, 5);
    }

    private static void ApplyRowBorders(ExcelWorksheet ws, int row, int fromCol, int toCol)
    {
        for (int col = fromCol; col <= toCol; col++)
        {
            var border = ws.Cells[row, col].Style.Border;
            border.Top.Style = ExcelBorderStyle.Thin;
            border.Bottom.Style = ExcelBorderStyle.Thin;
            border.Left.Style = ExcelBorderStyle.Thin;
            border.Right.Style = ExcelBorderStyle.Thin;
        }
    }
}