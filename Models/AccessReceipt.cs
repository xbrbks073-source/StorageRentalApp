using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace StorageRentalApp.Models;

[Table("access_receipts")]
public class AccessReceipt
{
    [Key]
    public int Id { get; set; }

    [Required]
    [Display(Name = "Сессия аренды")]
    public int RentalSessionId { get; set; }

    [ForeignKey(nameof(RentalSessionId))]
    public RentalSession? RentalSession { get; set; }

    [Required]
    [MaxLength(100)]
    [Display(Name = "Токен QR-кода")]
    public string QrToken { get; set; } = "";

    [Display(Name = "Время выдачи")]
    public DateTime IssuedAt { get; set; }

    [Display(Name = "Срок действия")]
    public DateTime ExpiresAt { get; set; }
}