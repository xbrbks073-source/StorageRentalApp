using Microsoft.EntityFrameworkCore;
using StorageRentalApp.Models;

namespace StorageRentalApp.Data;

public class ApplicationContext : DbContext
{
    public DbSet<CellType> CellTypes { get; set; }
    public DbSet<Cell> Cells { get; set; }
    public DbSet<Renter> Renters { get; set; }
    public DbSet<RentalSession> RentalSessions { get; set; }
    public DbSet<Payment> Payments { get; set; }
    public DbSet<AccessReceipt> AccessReceipts { get; set; }

    public ApplicationContext(DbContextOptions<ApplicationContext> options)
        : base(options)
    {
    }

    protected override void OnModelCreating(ModelBuilder modelBuilder)
    {
        base.OnModelCreating(modelBuilder);

        // Настройка типа timestamp without time zone для всех DateTime в PostgreSQL
        modelBuilder.Entity<Renter>()
            .Property(r => r.RegistrationDate)
            .HasColumnType("timestamp without time zone");

        modelBuilder.Entity<RentalSession>()
            .Property(s => s.StartTime)
            .HasColumnType("timestamp without time zone");

        modelBuilder.Entity<RentalSession>()
            .Property(s => s.PlannedEndTime)
            .HasColumnType("timestamp without time zone");

        modelBuilder.Entity<Payment>()
            .Property(p => p.PaymentDateTime)
            .HasColumnType("timestamp without time zone");

        modelBuilder.Entity<AccessReceipt>()
            .Property(a => a.IssuedAt)
            .HasColumnType("timestamp without time zone");

        modelBuilder.Entity<AccessReceipt>()
            .Property(a => a.ExpiresAt)
            .HasColumnType("timestamp without time zone");

        // Внешние ключи и запрет каскадного удаления (DeleteBehavior.Restrict)
        modelBuilder.Entity<Cell>()
            .HasOne(c => c.CellType)
            .WithMany(ct => ct.Cells)
            .HasForeignKey(c => c.CellTypeId)
            .OnDelete(DeleteBehavior.Restrict);

        modelBuilder.Entity<RentalSession>()
            .HasOne(s => s.Renter)
            .WithMany(r => r.RentalSessions)
            .HasForeignKey(s => s.RenterId)
            .OnDelete(DeleteBehavior.Restrict);

        modelBuilder.Entity<RentalSession>()
            .HasOne(s => s.Cell)
            .WithMany(c => c.RentalSessions)
            .HasForeignKey(s => s.CellId)
            .OnDelete(DeleteBehavior.Restrict);

        modelBuilder.Entity<Payment>()
            .HasOne(p => p.RentalSession)
            .WithMany(s => s.Payments)
            .HasForeignKey(p => p.RentalSessionId)
            .OnDelete(DeleteBehavior.Restrict);

        // Связь 1:1 между Сессией аренды и Чеком доступа
        modelBuilder.Entity<AccessReceipt>()
            .HasOne(a => a.RentalSession)
            .WithOne(s => s.AccessReceipt)
            .HasForeignKey<AccessReceipt>(a => a.RentalSessionId)
            .OnDelete(DeleteBehavior.Restrict);

        modelBuilder.Entity<AccessReceipt>()
            .HasIndex(a => a.RentalSessionId)
            .IsUnique();

        // Уникальный индекс на телефон арендатора
        modelBuilder.Entity<Renter>()
            .HasIndex(r => r.PhoneNumber)
            .IsUnique();

        // Сидирование тестовых данных (HasData)
        modelBuilder.Entity<CellType>().HasData(
            new CellType { Id = 1, Name = "S", Height = 300, Width = 400, Depth = 600, BaseHourlyRate = 100.00m },
            new CellType { Id = 2, Name = "M", Height = 500, Width = 500, Depth = 800, BaseHourlyRate = 150.00m },
            new CellType { Id = 3, Name = "L", Height = 900, Width = 500, Depth = 800, BaseHourlyRate = 220.00m },
            new CellType { Id = 4, Name = "XL", Height = 1800, Width = 600, Depth = 900, BaseHourlyRate = 300.00m }
        );

        modelBuilder.Entity<Cell>().HasData(
            new Cell { Id = 1, CellTypeId = 1, CellNumber = "101", LockerNumber = "Ш-1", WaitingHall = "Зал ожидания № 1", Status = "Свободна" },
            new Cell { Id = 2, CellTypeId = 1, CellNumber = "102", LockerNumber = "Ш-1", WaitingHall = "Зал ожидания № 1", Status = "Свободна" },
            new Cell { Id = 3, CellTypeId = 2, CellNumber = "201", LockerNumber = "Ш-2", WaitingHall = "Зал ожидания № 1", Status = "Занята" },
            new Cell { Id = 4, CellTypeId = 2, CellNumber = "202", LockerNumber = "Ш-2", WaitingHall = "Зал ожидания № 1", Status = "Свободна" },
            new Cell { Id = 5, CellTypeId = 3, CellNumber = "301", LockerNumber = "Ш-3", WaitingHall = "Зал ожидания № 2", Status = "Свободна" },
            new Cell { Id = 6, CellTypeId = 3, CellNumber = "302", LockerNumber = "Ш-3", WaitingHall = "Зал ожидания № 2", Status = "Задолженность" },
            new Cell { Id = 7, CellTypeId = 4, CellNumber = "401", LockerNumber = "Ш-4", WaitingHall = "Зал ожидания № 2", Status = "Свободна" },
            new Cell { Id = 8, CellTypeId = 2, CellNumber = "203", LockerNumber = "Ш-4", WaitingHall = "Зал ожидания № 2", Status = "Свободна" }
        );

        modelBuilder.Entity<Renter>().HasData(
            new Renter { Id = 1, PhoneNumber = "+7 (916) 543-21-00", RegistrationDate = new DateTime(2026, 12, 1, 10, 0, 0) },
            new Renter { Id = 2, PhoneNumber = "+7 (925) 111-22-33", RegistrationDate = new DateTime(2026, 12, 2, 14, 30, 0) },
            new Renter { Id = 3, PhoneNumber = "+7 (903) 777-88-99", RegistrationDate = new DateTime(2026, 12, 3, 9, 15, 0) }
        );

        modelBuilder.Entity<RentalSession>().HasData(
            new RentalSession
            {
                Id = 1,
                RenterId = 1,
                CellId = 3,
                StartTime = new DateTime(2026, 12, 19, 8, 0, 0),
                PlannedEndTime = new DateTime(2026, 12, 19, 12, 0, 0),
                TotalCost = 600.00m,
                Status = "Активна"
            },
            new RentalSession
            {
                Id = 2,
                RenterId = 2,
                CellId = 1,
                StartTime = new DateTime(2026, 12, 18, 10, 0, 0),
                PlannedEndTime = new DateTime(2026, 12, 18, 13, 0, 0),
                TotalCost = 300.00m,
                Status = "Завершена"
            }
        );

        modelBuilder.Entity<Payment>().HasData(
            new Payment
            {
                Id = 1,
                RentalSessionId = 1,
                PaymentDateTime = new DateTime(2026, 12, 19, 8, 1, 0),
                Amount = 600.00m,
                OperationType = "Первичная оплата",
                TransactionStatus = "Успешно"
            }
        );

        modelBuilder.Entity<AccessReceipt>().HasData(
            new AccessReceipt
            {
                Id = 1,
                RentalSessionId = 1,
                QrToken = "TR-2026-0001",
                IssuedAt = new DateTime(2026, 12, 19, 8, 1, 0),
                ExpiresAt = new DateTime(2026, 12, 19, 12, 0, 0)
            }
        );
    }
}