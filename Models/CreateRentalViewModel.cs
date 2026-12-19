using System.ComponentModel.DataAnnotations;

namespace StorageRentalApp.Models;

public class CellTypeSummaryItem
{
    public int Id { get; set; }
    public string Name { get; set; } = "";
    public string DimensionsCm { get; set; } = "";
    public decimal BaseHourlyRate { get; set; }
    public int FreeCount { get; set; }
}

public class CreateRentalViewModel
{
    [Required(ErrorMessage = "Выберите арендатора")]
    [Range(1, int.MaxValue, ErrorMessage = "Выберите арендатора")]
    [Display(Name = "Арендатор")]
    public int RenterId { get; set; }

    [Required(ErrorMessage = "Выберите зал ожидания")]
    [Display(Name = "Зал ожидания")]
    public string WaitingHall { get; set; } = "";

    [Required(ErrorMessage = "Выберите типоразмер ячейки")]
    [Range(1, int.MaxValue, ErrorMessage = "Выберите типоразмер ячейки")]
    [Display(Name = "Типоразмер ячейки")]
    public int CellTypeId { get; set; }

    [Required(ErrorMessage = "Укажите срок хранения")]
    [Range(1, 24, ErrorMessage = "Срок хранения должен быть от 1 до 24 часов")]
    [Display(Name = "Срок хранения (часов)")]
    public int DurationHours { get; set; } = 2;

    public List<CellTypeSummaryItem> AvailableTypes { get; set; } = new();
}