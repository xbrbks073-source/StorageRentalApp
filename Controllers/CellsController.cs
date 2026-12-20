using StorageRentalApp.Services;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.Rendering;
using Microsoft.EntityFrameworkCore;
using StorageRentalApp.Data;
using StorageRentalApp.Models;

namespace StorageRentalApp.Controllers;

public class CellsController : Controller
{
    private readonly ApplicationContext _db;
    private readonly ExcelReportService _excelReportService;

    public CellsController(ApplicationContext db, ExcelReportService excelReportService)
    {
        _db = db;
        _excelReportService = excelReportService;
    }

    // GET: /Cells
    public async Task<IActionResult> Index(string? waitingHall, int? cellTypeId, string? status)
    {
        var query = _db.Cells
            .Include(c => c.CellType)
            .AsNoTracking()
            .AsQueryable();

        if (!string.IsNullOrWhiteSpace(waitingHall))
            query = query.Where(c => c.WaitingHall == waitingHall);

        if (cellTypeId.HasValue)
            query = query.Where(c => c.CellTypeId == cellTypeId.Value);

        if (!string.IsNullOrWhiteSpace(status))
            query = query.Where(c => c.Status == status);

        await PopulateFilterListsAsync(waitingHall, cellTypeId, status);

        var cells = await query
            .OrderBy(c => c.WaitingHall)
            .ThenBy(c => c.LockerNumber)
            .ThenBy(c => c.CellNumber)
            .ToListAsync();

        return View(cells);
    }

    // GET: /Cells/DownloadCellsExcel
    public async Task<IActionResult> DownloadCellsExcel()
    {
        var cells = await _db.Cells
            .AsNoTracking()
            .OrderBy(c => c.Id)
            .ToListAsync();

        var fileBytes = _excelReportService.GenerateCellsDirectoryReport(cells);
        return File(
            fileBytes,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "Cells_Directory.xlsx");
    }

    // GET: /Cells/Details/5
    public async Task<IActionResult> Details(int? id)
    {
        if (id == null) return NotFound();

        var cell = await _db.Cells
            .Include(c => c.CellType)
            .Include(c => c.RentalSessions)
                .ThenInclude(s => s.Renter)
            .AsNoTracking()
            .FirstOrDefaultAsync(c => c.Id == id);

        if (cell == null) return NotFound();

        return View(cell);
    }

    // GET: /Cells/Create
    public async Task<IActionResult> Create()
    {
        await PopulateFormListsAsync();
        return View(new Cell { Status = "Свободна" });
    }

    // POST: /Cells/Create
    [HttpPost]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> Create(Cell cell)
    {
        if (!ModelState.IsValid)
        {
            await PopulateFormListsAsync(cell.CellTypeId, cell.Status);
            return View(cell);
        }

        _db.Cells.Add(cell);
        await _db.SaveChangesAsync();
        TempData["Success"] = $"Ячейка № {cell.CellNumber} (шкаф {cell.LockerNumber}) добавлена.";
        return RedirectToAction(nameof(Index));
    }

    // GET: /Cells/Edit/5
    public async Task<IActionResult> Edit(int? id)
    {
        if (id == null) return NotFound();

        var cell = await _db.Cells.FindAsync(id);
        if (cell == null) return NotFound();

        await PopulateFormListsAsync(cell.CellTypeId, cell.Status);
        return View(cell);
    }

    // POST: /Cells/Edit/5
    [HttpPost]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> Edit(int id, Cell cell)
    {
        if (id != cell.Id) return NotFound();

        if (!ModelState.IsValid)
        {
            await PopulateFormListsAsync(cell.CellTypeId, cell.Status);
            return View(cell);
        }

        _db.Update(cell);
        await _db.SaveChangesAsync();
        TempData["Success"] = $"Данные ячейки № {cell.CellNumber} обновлены.";
        return RedirectToAction(nameof(Index));
    }

    // POST: /Cells/Delete/5
    [HttpPost, ActionName("Delete")]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> DeleteConfirmed(int id)
    {
        var cell = await _db.Cells.FindAsync(id);
        if (cell != null)
        {
            try
            {
                _db.Cells.Remove(cell);
                await _db.SaveChangesAsync();
                TempData["Success"] = $"Ячейка № {cell.CellNumber} удалена.";
            }
            catch (DbUpdateException)
            {
                TempData["Error"] = $"Нельзя удалить ячейку № {cell.CellNumber}, так как по ней есть сессии аренды (ограничение внешнего ключа).";
            }
        }
        return RedirectToAction(nameof(Index));
    }

    private async Task PopulateFormListsAsync(int? selectedTypeId = null, string? selectedStatus = null)
    {
        var types = await _db.CellTypes
            .OrderBy(t => t.Id)
            .Select(t => new
            {
                t.Id,
                Display = $"{t.Name} ({t.Height}×{t.Width}×{t.Depth} мм — {t.BaseHourlyRate:0.00} ₽/ч)"
            })
            .ToListAsync();

        ViewBag.CellTypes = new SelectList(types, "Id", "Display", selectedTypeId);
        ViewBag.Statuses = new SelectList(new[] { "Свободна", "Занята", "Задолженность" }, selectedStatus);
    }

    private async Task PopulateFilterListsAsync(string? waitingHall, int? cellTypeId, string? status)
    {
        var halls = await _db.Cells
            .Select(c => c.WaitingHall)
            .Distinct()
            .OrderBy(h => h)
            .ToListAsync();

        var types = await _db.CellTypes
            .OrderBy(t => t.Id)
            .Select(t => new { t.Id, Display = $"{t.Name} ({t.BaseHourlyRate:0} ₽/ч)" })
            .ToListAsync();

        ViewBag.WaitingHalls = new SelectList(halls, waitingHall);
        ViewBag.CellTypes = new SelectList(types, "Id", "Display", cellTypeId);
        ViewBag.Statuses = new SelectList(new[] { "Свободна", "Занята", "Задолженность" }, status);
    }
}