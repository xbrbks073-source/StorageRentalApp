using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace StorageRentalApp.Models;

[Table("payments")]
public class Payment
{
    [Key]
    public int Id { get; set; }

    [Required]
    [Display(Name = "Сессия аренды")]
    public int RentalSessionId { get; set; }

    [ForeignKey(nameof(RentalSessionId))]
    public RentalSession? RentalSession { get; set; }

    [Display(Name = "Дата и время платежа")]
    public DateTime PaymentDateTime { get; set; }

    [Column(TypeName = "numeric(10,2)")]
    [Range(0.01, 1000000)]
    [Display(Name = "Сумма (₽)")]
    public decimal Amount { get; set; }

    [Required]
    [MaxLength(50)]
    [Display(Name = "Тип операции")]
    public string OperationType { get; set; } = "Первичная оплата";

    [Required]
    [MaxLength(30)]
    [Display(Name = "Статус транзакции")]
    public string TransactionStatus { get; set; } = "Успешно";
}