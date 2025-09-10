using System.ComponentModel.DataAnnotations;

namespace ExcelToDB.Models
{
    public class Item
    {
        [Key]
        public int ItemID { get; set; } // Первичный ключ, автоинкремент

        public int? Id { get; set; } // Может быть null
        public string Name { get; set; } = string.Empty;
        public string Order { get; set; } = string.Empty;
        public DateTime? Date { get; set; } // Может быть null
    }
}
