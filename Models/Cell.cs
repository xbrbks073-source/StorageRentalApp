using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace StorageRentalApp.Models;

[Table("cells")]
public class Cell
{
    [Key]
    public int Id { get; set; }

    [Required(ErrorMessage = "Выберите типоразмер")]
    [Range(1, int.MaxValue, ErrorMessage = "Выберите типоразмер")]
    [Display(Name = "Типоразмер")]
    public int CellTypeId { get; set; }

    [ForeignKey(nameof(CellTypeId))]
    public CellType? CellType { get; set; }

    [Required(ErrorMessage = "Введите номер ячейки")]
    [StringLength(20, MinimumLength = 1, ErrorMessage = "От 1 до 20 символов")]
    [Display(Name = "Номер ячейки")]
    public string CellNumber { get; set; } = "";

    [Required(ErrorMessage = "Введите номер шкафа")]
    [StringLength(20, MinimumLength = 1, ErrorMessage = "От 1 до 20 символов")]
    [Display(Name = "Номер шкафа")]
    public string LockerNumber { get; set; } = "";

    [Required(ErrorMessage = "Укажите зал ожидания")]
    [StringLength(100, MinimumLength = 2, ErrorMessage = "От 2 до 100 символов")]
    [Display(Name = "Зал ожидания")]
    public string WaitingHall { get; set; } = "";

    [Required(ErrorMessage = "Выберите статус ячейки")]
    [MaxLength(30)]
    [RegularExpression("^(Свободна|Занята|Задолженность)$",
        ErrorMessage = "Допустимые статусы: Свободна, Занята, Задолженность")]
    [Display(Name = "Статус")]
    public string Status { get; set; } = "Свободна";

    public List<RentalSession> RentalSessions { get; set; } = new();
}