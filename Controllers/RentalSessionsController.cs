using StorageRentalApp.Services;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.Rendering;
using Microsoft.EntityFrameworkCore;
using QRCoder;
using StorageRentalApp.Data;
using StorageRentalApp.Models;

namespace StorageRentalApp.Controllers;

public class RentalSessionsController : Controller
{
    private readonly ApplicationContext _db;
    private readonly ExcelReportService _excelReportService;

    public RentalSessionsController(ApplicationContext db, ExcelReportService excelReportService)
    {
        _db = db;
        _excelReportService = excelReportService;
    }

    // GET: /RentalSessions
    public async Task<IActionResult> Index(string? waitingHall, string? status)
    {
        var query = _db.RentalSessions
            .Include(s => s.Renter)
            .Include(s => s.Cell)
                .ThenInclude(c => c!.CellType)
            .Include(s => s.AccessReceipt)
            .AsNoTracking()
            .AsQueryable();

        if (!string.IsNullOrWhiteSpace(waitingHall))
            query = query.Where(s => s.Cell != null && s.Cell.WaitingHall == waitingHall);

        if (!string.IsNullOrWhiteSpace(status))
            query = query.Where(s => s.Status == status);

        var halls = await _db.Cells
            .Select(c => c.WaitingHall)
            .Distinct()
            .OrderBy(h => h)
            .ToListAsync();

        ViewBag.WaitingHalls = new SelectList(halls, waitingHall);
        ViewBag.Statuses = new SelectList(
            new[] { "Бронь 10 мин", "Активна", "Завершена", "Отменена" }, status);
        ViewBag.TypeSummaries = await GetTypeSummariesAsync();

        var sessions = await query
            .OrderByDescending(s => s.Id)
            .ToListAsync();

        return View(sessions);
    }

    // GET: /RentalSessions/Details/5
    public async Task<IActionResult> Details(int? id)
    {
        if (id == null) return NotFound();

        var session = await _db.RentalSessions
            .Include(s => s.Renter)
            .Include(s => s.Cell)
                .ThenInclude(c => c!.CellType)
            .Include(s => s.Payments)
            .Include(s => s.AccessReceipt)
            .FirstOrDefaultAsync(s => s.Id == id);

        if (session == null) return NotFound();

        // Проверка 10-минутного таймера по времени в PostgreSQL (не сбрасывается при F5)
        if (session.Status == "Бронь 10 мин")
        {
            var expiresAt = session.StartTime.AddMinutes(10);
            var remainingSeconds = (int)Math.Ceiling((expiresAt - DateTime.Now).TotalSeconds);

            if (remainingSeconds <= 0)
            {
                session.Status = "Отменена";
                await _db.SaveChangesAsync();
                ViewBag.RemainingSeconds = 0;
                ViewBag.BookingExpired = true;
            }
            else
            {
                ViewBag.RemainingSeconds = remainingSeconds;
                ViewBag.BookingExpired = false;
            }
        }

        if (session.AccessReceipt != null)
        {
            var qrPayload = $"RECEIPT:{session.AccessReceipt.QrToken}|CELL:{session.Cell?.CellNumber}|UNTIL:{session.PlannedEndTime:yyyy-MM-dd HH:mm}";
            using var qrGenerator = new QRCodeGenerator();
            using var qrData = qrGenerator.CreateQrCode(qrPayload, QRCodeGenerator.ECCLevel.Q);
            using var qrCode = new PngByteQRCode(qrData);
            ViewBag.QrCodeBase64 = Convert.ToBase64String(qrCode.GetGraphic(8));
        }

        return View(session);
    }

    public async Task<IActionResult> DownloadReceiptExcel(int? id)
    {
        if (id == null) return NotFound();

        var session = await _db.RentalSessions
            .Include(s => s.Renter)
            .Include(s => s.Cell)
                .ThenInclude(c => c!.CellType)
            .Include(s => s.Payments)
            .Include(s => s.AccessReceipt)
            .AsNoTracking()
            .FirstOrDefaultAsync(s => s.Id == id);

        if (session == null) return NotFound();

        var fileBytes = _excelReportService.GenerateRentalReceipt(session);
        var fileName = $"Receipt_Session_{session.Id}.xlsx";

        return File(
            fileBytes,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            fileName);
    }

    public async Task<IActionResult> DownloadPeriodSummaryExcel(DateTime? dateFrom, DateTime? dateTo)
    {
        var from = (dateFrom ?? DateTime.Today.AddDays(-30)).Date;
        var to = (dateTo ?? DateTime.Today).Date;
        if (to < from) to = from;

        var toExclusive = to.AddDays(1);

        var sessions = await _db.RentalSessions
            .Include(s => s.Renter)
            .Include(s => s.Cell)
                .ThenInclude(c => c!.CellType)
            .Where(s => s.StartTime >= from && s.StartTime < toExclusive)
            .AsNoTracking()
            .ToListAsync();

        var cellTypes = await _db.CellTypes
            .AsNoTracking()
            .OrderBy(t => t.Id)
            .ToListAsync();

        var fileBytes = _excelReportService.GeneratePeriodSummaryReport(sessions, cellTypes, from, to);
        var fileName = $"Summary_Report_{from:yyyyMMdd}_{to:yyyyMMdd}.xlsx";

        return File(
            fileBytes,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            fileName);
    }

    // GET: /RentalSessions/Create
    public async Task<IActionResult> Create()
    {
        var vm = new CreateRentalViewModel
        {
            CellTypeId = 1,
            DurationHours = 2
        };
        await PopulateCreateViewModelAsync(vm);
        return View(vm);
    }

    // POST: /RentalSessions/Create
    [HttpPost]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> Create(CreateRentalViewModel vm)
    {
        if (!ModelState.IsValid)
        {
            await PopulateCreateViewModelAsync(vm);
            return View(vm);
        }

        await using var transaction = await _db.Database.BeginTransactionAsync();

        var bookingCutoff = DateTime.Now.AddMinutes(-10);

        bool renterHasActiveBooking = await _db.RentalSessions.AnyAsync(s =>
            s.RenterId == vm.RenterId &&
            s.Status == "Бронь 10 мин" &&
            s.StartTime > bookingCutoff);

        if (renterHasActiveBooking)
        {
            ModelState.AddModelError(nameof(vm.RenterId),
                "У выбранного арендатора уже есть активная неоплаченная бронь (10 мин). Завершите оплату или отмените её.");
            await PopulateCreateViewModelAsync(vm);
            return View(vm);
        }

        var candidateCells = await _db.Cells
            .Include(c => c.CellType)
            .Where(c => c.WaitingHall == vm.WaitingHall
                     && c.CellTypeId == vm.CellTypeId
                     && c.Status == "Свободна")
            .OrderBy(c => c.Id)
            .ToListAsync();

        var activeBookedCellIds = await _db.RentalSessions
            .Where(s => s.Status == "Бронь 10 мин" && s.StartTime > bookingCutoff)
            .Select(s => s.CellId)
            .ToListAsync();

        var freeCell = candidateCells.FirstOrDefault(c => !activeBookedCellIds.Contains(c.Id));

        if (freeCell == null || freeCell.CellType == null)
        {
            ModelState.AddModelError("",
                $"В зале «{vm.WaitingHall}» сейчас нет свободных ячеек выбранного типоразмера.");
            await PopulateCreateViewModelAsync(vm);
            return View(vm);
        }

        var now = DateTime.Now;
        var startTime = new DateTime(now.Year, now.Month, now.Day, now.Hour, now.Minute, now.Second);
        var plannedEndTime = startTime.AddHours(vm.DurationHours);

        var (_, _, totalCost) = CalculateCostByTariff(freeCell.CellType.BaseHourlyRate, vm.DurationHours);

        var session = new RentalSession
        {
            RenterId = vm.RenterId,
            CellId = freeCell.Id,
            StartTime = startTime,
            PlannedEndTime = plannedEndTime,
            TotalCost = totalCost,
            Status = "Бронь 10 мин"
        };

        _db.RentalSessions.Add(session);
        await _db.SaveChangesAsync();
        await transaction.CommitAsync();

        TempData["Success"] = $"Ячейка № {freeCell.CellNumber} (Шкаф {freeCell.LockerNumber}) забронирована на 10 минут. Подтвердите оплату.";
        return RedirectToAction(nameof(Details), new { id = session.Id });
    }

    // POST: /RentalSessions/Pay/5
    [HttpPost]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> Pay(int id)
    {
        await using var transaction = await _db.Database.BeginTransactionAsync();

        var session = await _db.RentalSessions
            .Include(s => s.Cell)
            .Include(s => s.AccessReceipt)
            .FirstOrDefaultAsync(s => s.Id == id);

        if (session == null || session.Cell == null) return NotFound();

        if (session.Status != "Бронь 10 мин")
        {
            TempData["Error"] = "Оплата возможна только для активной 10-минутной брони.";
            return RedirectToAction(nameof(Details), new { id });
        }

        if (session.StartTime.AddMinutes(10) <= DateTime.Now)
        {
            session.Status = "Отменена";
            await _db.SaveChangesAsync();
            await transaction.CommitAsync();
            TempData["Error"] = "Время удержания брони (10 минут) истекло, бронь снята.";
            return RedirectToAction(nameof(Details), new { id });
        }

        var now = DateTime.Now;
        var payTime = new DateTime(now.Year, now.Month, now.Day, now.Hour, now.Minute, now.Second);

        _db.Payments.Add(new Payment
        {
            RentalSessionId = session.Id,
            PaymentDateTime = payTime,
            Amount = session.TotalCost,
            OperationType = "Первичная оплата",
            TransactionStatus = "Успешно"
        });

        if (session.AccessReceipt == null)
        {
            _db.AccessReceipts.Add(new AccessReceipt
            {
                RentalSessionId = session.Id,
                QrToken = $"TR-{now:yyyy}-{session.Id:D4}",
                IssuedAt = payTime,
                ExpiresAt = session.PlannedEndTime
            });
        }

        session.Status = "Активна";
        session.Cell.Status = "Занята";

        await _db.SaveChangesAsync();
        await transaction.CommitAsync();

        TempData["Success"] = $"Оплата {session.TotalCost:0.00} ₽ прошла успешно! Сформирован электронный чек с QR-кодом.";
        return RedirectToAction(nameof(Details), new { id = session.Id });
    }

    // POST: /RentalSessions/ExpireBooking/5 (вызывается автоматически по окончании 10-мин таймера)
    [HttpPost]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> ExpireBooking(int id)
    {
        var session = await _db.RentalSessions.FindAsync(id);
        if (session != null && session.Status == "Бронь 10 мин")
        {
            session.Status = "Отменена";
            await _db.SaveChangesAsync();
        }
        return Ok();
    }

    // POST: /RentalSessions/CancelBooking/5
    [HttpPost]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> CancelBooking(int id)
    {
        var session = await _db.RentalSessions.FindAsync(id);
        if (session == null) return NotFound();

        if (session.Status == "Бронь 10 мин")
        {
            session.Status = "Отменена";
            await _db.SaveChangesAsync();
            TempData["Success"] = $"Бронь #{id} отменена, ячейка снова свободна.";
        }

        return RedirectToAction(nameof(Create));
    }

    // GET: /RentalSessions/Edit/5
    public async Task<IActionResult> Edit(int? id)
    {
        if (id == null) return NotFound();

        var session = await _db.RentalSessions
            .Include(s => s.Cell)
                .ThenInclude(c => c!.CellType)
            .FirstOrDefaultAsync(s => s.Id == id);

        if (session == null) return NotFound();

        await PopulateEditListsAsync(session);
        return View(session);
    }

    // POST: /RentalSessions/Edit/5
    [HttpPost]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> Edit(int id, RentalSession session)
    {
        if (id != session.Id) return NotFound();

        if (session.PlannedEndTime <= session.StartTime)
        {
            ModelState.AddModelError(nameof(session.PlannedEndTime),
                "Плановое время окончания должно быть позже времени начала.");
        }

        var cell = await _db.Cells
            .Include(c => c.CellType)
            .FirstOrDefaultAsync(c => c.Id == session.CellId);

        if (cell?.CellType == null) return NotFound();

        if (!ModelState.IsValid)
        {
            session.Cell = cell;
            await PopulateEditListsAsync(session);
            return View(session);
        }

        var totalMinutes = (session.PlannedEndTime - session.StartTime).TotalMinutes;
        var hours = Math.Max(1, (int)Math.Ceiling(totalMinutes / 60.0));
        var (_, _, totalCost) = CalculateCostByTariff(cell.CellType.BaseHourlyRate, hours);
        session.TotalCost = totalCost;

        if (session.Status == "Активна")
            cell.Status = "Занята";
        else if (session.Status is "Завершена" or "Отменена")
            cell.Status = "Свободна";

        _db.Update(session);
        await _db.SaveChangesAsync();

        TempData["Success"] = $"Сессия #{session.Id} обновлена. Стоимость по тарифной сетке: {session.TotalCost:0.00} ₽.";
        return RedirectToAction(nameof(Index));
    }

    // POST: /RentalSessions/Delete/5
    [HttpPost, ActionName("Delete")]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> DeleteConfirmed(int id)
    {
        var session = await _db.RentalSessions
            .Include(s => s.Cell)
            .FirstOrDefaultAsync(s => s.Id == id);

        if (session != null)
        {
            try
            {
                if (session.Cell != null && session.Status == "Активна")
                    session.Cell.Status = "Свободна";

                _db.RentalSessions.Remove(session);
                await _db.SaveChangesAsync();
                TempData["Success"] = $"Сессия #{id} удалена.";
            }
            catch (DbUpdateException)
            {
                TempData["Error"] = $"Нельзя удалить сессию #{id}, так как с ней связаны платежи или чек доступа (ограничение внешнего ключа).";
            }
        }

        return RedirectToAction(nameof(Index));
    }

    private static (decimal RatePerHour, string TariffName, decimal TotalCost) CalculateCostByTariff(
        decimal baseHourlyRate, int hours)
    {
        if (hours < 1) hours = 1;

        decimal multiplier;
        string tariffName;

        if (hours <= 2)
        {
            multiplier = 1.00m;
            tariffName = "Базовый (1–2 ч)";
        }
        else if (hours <= 5)
        {
            multiplier = 0.90m;
            tariffName = "Стандарт (3–5 ч)";
        }
        else if (hours <= 11)
        {
            multiplier = 0.80m;
            tariffName = "Длительный (6–11 ч)";
        }
        else
        {
            multiplier = 0.60m;
            tariffName = "Полусуточный / суточный (12–24 ч)";
        }

        var effectiveRate = Math.Round(baseHourlyRate * multiplier, 2);
        var totalCost = Math.Round(effectiveRate * hours, 2);
        return (effectiveRate, tariffName, totalCost);
    }

    private async Task<List<CellTypeSummaryItem>> GetTypeSummariesAsync()
    {
        var bookingCutoff = DateTime.Now.AddMinutes(-10);
        var activeBookedIds = (await _db.RentalSessions
            .Where(s => s.Status == "Бронь 10 мин" && s.StartTime > bookingCutoff)
            .Select(s => s.CellId)
            .ToListAsync()).ToHashSet();

        var cellTypes = await _db.CellTypes
            .Include(t => t.Cells)
            .AsNoTracking()
            .OrderBy(t => t.Id)
            .ToListAsync();

        return cellTypes.Select(t => new CellTypeSummaryItem
        {
            Id = t.Id,
            Name = t.Name,
            DimensionsCm = $"{t.Height / 10}×{t.Width / 10}×{t.Depth / 10} см",
            BaseHourlyRate = t.BaseHourlyRate,
            FreeCount = t.Cells.Count(c => c.Status == "Свободна" && !activeBookedIds.Contains(c.Id))
        }).ToList();
    }

    private async Task PopulateCreateViewModelAsync(CreateRentalViewModel vm)
    {
        vm.AvailableTypes = await GetTypeSummariesAsync();

        var renters = await _db.Renters
            .OrderBy(r => r.Id)
            .Select(r => new { r.Id, Display = $"{r.PhoneNumber} (ID {r.Id})" })
            .ToListAsync();

        var halls = await _db.Cells
            .Select(c => c.WaitingHall)
            .Distinct()
            .OrderBy(h => h)
            .ToListAsync();

        ViewBag.Renters = new SelectList(renters, "Id", "Display", vm.RenterId);
        ViewBag.Halls = new SelectList(halls, vm.WaitingHall);
    }

    private async Task PopulateEditListsAsync(RentalSession session)
    {
        var renters = await _db.Renters
            .OrderBy(r => r.Id)
            .Select(r => new { r.Id, Display = $"{r.PhoneNumber} (ID {r.Id})" })
            .ToListAsync();

        ViewBag.Renters = new SelectList(renters, "Id", "Display", session.RenterId);
        ViewBag.Statuses = new SelectList(
            new[] { "Бронь 10 мин", "Активна", "Завершена", "Отменена" }, session.Status);
    }
}