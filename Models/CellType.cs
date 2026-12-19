using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace StorageRentalApp.Models;

[Table("cell_types")]
public class CellType
{
    [Key]
    public int Id { get; set; }

    [Required(ErrorMessage = "Укажите название типоразмера")]
    [MaxLength(10)]
    [Display(Name = "Типоразмер")]
    public string Name { get; set; } = "";

    [Range(1, 5000, ErrorMessage = "Высота должна быть от 1 до 5000 мм")]
    [Display(Name = "Высота (мм)")]
    public int Height { get; set; }

    [Range(1, 5000, ErrorMessage = "Ширина должна быть от 1 до 5000 мм")]
    [Display(Name = "Ширина (мм)")]
    public int Width { get; set; }

    [Range(1, 5000, ErrorMessage = "Глубина должна быть от 1 до 5000 мм")]
    [Display(Name = "Глубина (мм)")]
    public int Depth { get; set; }

    [Column(TypeName = "numeric(10,2)")]
    [Range(1, 100000, ErrorMessage = "Ставка должна быть положительной")]
    [Display(Name = "Базовая ставка (₽/час)")]
    public decimal BaseHourlyRate { get; set; }

    public List<Cell> Cells { get; set; } = new();
}