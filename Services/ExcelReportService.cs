using System.Drawing;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using QRCoder;
using StorageRentalApp.Models;

namespace StorageRentalApp.Services;

public class ExcelReportService
{
    public byte[] GenerateRentalReceipt(RentalSession session)
    {
        // Установка некоммерческой лицензии EPPlus (как в методичке)
        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

        using var package = new ExcelPackage();
        var ws = package.Workbook.Worksheets.Add($"Квитанция #{session.Id}");

        // Базовые настройки шрифта и ширины колонок
        ws.Cells.Style.Font.Name = "Calibri";
        ws.Cells.Style.Font.Size = 11;

        ws.Column(1).Width = 6;   // A - №
        ws.Column(2).Width = 30;  // B - Параметр / Дата
        ws.Column(3).Width = 26;  // C - Значение / Тип операции
        ws.Column(4).Width = 18;  // D - Статус
        ws.Column(5).Width = 18;  // E - Сумма

        // 1. Заголовок отчёта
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

        // 2. Общие сведения о заказе и ячейке
        int row = 4;
        AddSectionHeader(ws, row, "1. Сведения о заказе и назначенной ячейке");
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

        // 3. Расчёт стоимости по тарифной сетке (с формулами Excel)
        row++;
        AddSectionHeader(ws, row, "2. Расчёт стоимости по тарифной сетке");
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

        int totalCostRow = row;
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

        // 4. Платёжные транзакции (с формулой SUM)
        row++;
        AddSectionHeader(ws, row, "3. Платёжные транзакции");
        row++;

        string[] payHeaders = { "№", "Дата и время", "Тип операции", "Статус", "Сумма (₽)" };
        for (int col = 1; col <= 5; col++)
        {
            ws.Cells[row, col].Value = payHeaders[col - 1];
            ws.Cells[row, col].Style.Font.Bold = true;
            ws.Cells[row, col].Style.Fill.PatternType = ExcelFillStyle.Solid;
            ws.Cells[row, col].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(241, 245, 249));
            ws.Cells[row, col].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
        }
        ApplyRowBorders(ws, row, 1, 5);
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

        // 5. Электронный чек и QR-код доступа
        row++;
        AddSectionHeader(ws, row, "4. Электронный чек и доступ к ячейке");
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
            // SetPosition принимает 0-индексы (row - строка, col 1 = колонка B)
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

        // Вычисляем все формулы перед сохранением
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

    private static void AddSectionHeader(ExcelWorksheet ws, int row, string title)
    {
        ws.Cells[row, 1, row, 5].Merge = true;
        ws.Cells[row, 1].Value = title;
        ws.Cells[row, 1].Style.Font.Bold = true;
        ws.Cells[row, 1].Style.Fill.PatternType = ExcelFillStyle.Solid;
        ws.Cells[row, 1].Style.Fill.BackgroundColor.SetColor(Color.FromArgb(219, 234, 254));
        ApplyRowBorders(ws, row, 1, 5);
        ws.Row(row).Height = 22;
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