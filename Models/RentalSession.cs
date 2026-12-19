using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace StorageRentalApp.Models;

[Table("rental_sessions")]
public class RentalSession
{
    [Key]
    public int Id { get; set; }

    [Required(ErrorMessage = "Выберите арендатора")]
    [Range(1, int.MaxValue, ErrorMessage = "Выберите арендатора")]
    [Display(Name = "Арендатор")]
    public int RenterId { get; set; }

    [ForeignKey(nameof(RenterId))]
    public Renter? Renter { get; set; }

    [Required(ErrorMessage = "Выберите ячейку")]
    [Range(1, int.MaxValue, ErrorMessage = "Выберите ячейку")]
    [Display(Name = "Ячейка")]
    public int CellId { get; set; }

    [ForeignKey(nameof(CellId))]
    public Cell? Cell { get; set; }

    [Required(ErrorMessage = "Укажите время начала")]
    [Display(Name = "Время начала")]
    public DateTime StartTime { get; set; }

    [Required(ErrorMessage = "Укажите плановое время окончания")]
    [Display(Name = "Плановое время окончания")]
    public DateTime PlannedEndTime { get; set; }

    [Column(TypeName = "numeric(10,2)")]
    [Range(0, 1000000, ErrorMessage = "Стоимость не может быть отрицательной")]
    [Display(Name = "Итоговая стоимость (₽)")]
    public decimal TotalCost { get; set; }

    [Required(ErrorMessage = "Укажите статус сессии")]
    [MaxLength(30)]
    [RegularExpression("^(Бронь 10 мин|Активна|Завершена|Отменена)$",
        ErrorMessage = "Допустимые статусы: Бронь 10 мин, Активна, Завершена, Отменена")]
    [Display(Name = "Статус сессии")]
    public string Status { get; set; } = "Бронь 10 мин";

    public List<Payment> Payments { get; set; } = new();
    public AccessReceipt? AccessReceipt { get; set; }
}