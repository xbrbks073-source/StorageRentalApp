using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace StorageRentalApp.Models;

[Table("renters")]
public class Renter
{
    [Key]
    public int Id { get; set; }

    [Required(ErrorMessage = "Укажите номер телефона")]
    [MaxLength(20)]
    [Display(Name = "Номер телефона")]
    public string PhoneNumber { get; set; } = "";

    [Display(Name = "Дата регистрации")]
    public DateTime RegistrationDate { get; set; }

    public List<RentalSession> RentalSessions { get; set; } = new();
}