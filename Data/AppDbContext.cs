using Microsoft.EntityFrameworkCore;
using ExcelToDB.Models;

namespace ExcelToDB.Data
{
    public class AppDbContext : DbContext
    {
        public AppDbContext(DbContextOptions<AppDbContext> options) : base(options) { }

        public DbSet<Item> Items { get; set; }

        protected override void OnModelCreating(ModelBuilder modelBuilder)
        {
            modelBuilder.Entity<Item>(entity =>
            {
                entity.HasKey(e => e.ItemID); // Явное указание первичного ключа

                // EF сам сгенерирует новый int + 1
                entity.Property(e => e.ItemID)
                      .ValueGeneratedOnAdd();
            });
        }
    }
}
