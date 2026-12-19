using System;
using Microsoft.EntityFrameworkCore.Migrations;
using Npgsql.EntityFrameworkCore.PostgreSQL.Metadata;

#nullable disable

#pragma warning disable CA1814 // Prefer jagged arrays over multidimensional

namespace StorageRentalApp.Migrations
{
    /// <inheritdoc />
    public partial class InitialCreate : Migration
    {
        /// <inheritdoc />
        protected override void Up(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.CreateTable(
                name: "cell_types",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    Name = table.Column<string>(type: "character varying(10)", maxLength: 10, nullable: false),
                    Height = table.Column<int>(type: "integer", nullable: false),
                    Width = table.Column<int>(type: "integer", nullable: false),
                    Depth = table.Column<int>(type: "integer", nullable: false),
                    BaseHourlyRate = table.Column<decimal>(type: "numeric(10,2)", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_cell_types", x => x.Id);
                });

            migrationBuilder.CreateTable(
                name: "renters",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    PhoneNumber = table.Column<string>(type: "character varying(20)", maxLength: 20, nullable: false),
                    RegistrationDate = table.Column<DateTime>(type: "timestamp without time zone", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_renters", x => x.Id);
                });

            migrationBuilder.CreateTable(
                name: "cells",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    CellTypeId = table.Column<int>(type: "integer", nullable: false),
                    CellNumber = table.Column<string>(type: "character varying(20)", maxLength: 20, nullable: false),
                    LockerNumber = table.Column<string>(type: "character varying(20)", maxLength: 20, nullable: false),
                    WaitingHall = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: false),
                    Status = table.Column<string>(type: "character varying(30)", maxLength: 30, nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_cells", x => x.Id);
                    table.ForeignKey(
                        name: "FK_cells_cell_types_CellTypeId",
                        column: x => x.CellTypeId,
                        principalTable: "cell_types",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Restrict);
                });

            migrationBuilder.CreateTable(
                name: "rental_sessions",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    RenterId = table.Column<int>(type: "integer", nullable: false),
                    CellId = table.Column<int>(type: "integer", nullable: false),
                    StartTime = table.Column<DateTime>(type: "timestamp without time zone", nullable: false),
                    PlannedEndTime = table.Column<DateTime>(type: "timestamp without time zone", nullable: false),
                    TotalCost = table.Column<decimal>(type: "numeric(10,2)", nullable: false),
                    Status = table.Column<string>(type: "character varying(30)", maxLength: 30, nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_rental_sessions", x => x.Id);
                    table.ForeignKey(
                        name: "FK_rental_sessions_cells_CellId",
                        column: x => x.CellId,
                        principalTable: "cells",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Restrict);
                    table.ForeignKey(
                        name: "FK_rental_sessions_renters_RenterId",
                        column: x => x.RenterId,
                        principalTable: "renters",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Restrict);
                });

            migrationBuilder.CreateTable(
                name: "access_receipts",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    RentalSessionId = table.Column<int>(type: "integer", nullable: false),
                    QrToken = table.Column<string>(type: "character varying(100)", maxLength: 100, nullable: false),
                    IssuedAt = table.Column<DateTime>(type: "timestamp without time zone", nullable: false),
                    ExpiresAt = table.Column<DateTime>(type: "timestamp without time zone", nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_access_receipts", x => x.Id);
                    table.ForeignKey(
                        name: "FK_access_receipts_rental_sessions_RentalSessionId",
                        column: x => x.RentalSessionId,
                        principalTable: "rental_sessions",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Restrict);
                });

            migrationBuilder.CreateTable(
                name: "payments",
                columns: table => new
                {
                    Id = table.Column<int>(type: "integer", nullable: false)
                        .Annotation("Npgsql:ValueGenerationStrategy", NpgsqlValueGenerationStrategy.IdentityByDefaultColumn),
                    RentalSessionId = table.Column<int>(type: "integer", nullable: false),
                    PaymentDateTime = table.Column<DateTime>(type: "timestamp without time zone", nullable: false),
                    Amount = table.Column<decimal>(type: "numeric(10,2)", nullable: false),
                    OperationType = table.Column<string>(type: "character varying(50)", maxLength: 50, nullable: false),
                    TransactionStatus = table.Column<string>(type: "character varying(30)", maxLength: 30, nullable: false)
                },
                constraints: table =>
                {
                    table.PrimaryKey("PK_payments", x => x.Id);
                    table.ForeignKey(
                        name: "FK_payments_rental_sessions_RentalSessionId",
                        column: x => x.RentalSessionId,
                        principalTable: "rental_sessions",
                        principalColumn: "Id",
                        onDelete: ReferentialAction.Restrict);
                });

            migrationBuilder.InsertData(
                table: "cell_types",
                columns: new[] { "Id", "BaseHourlyRate", "Depth", "Height", "Name", "Width" },
                values: new object[,]
                {
                    { 1, 100.00m, 600, 300, "S", 400 },
                    { 2, 150.00m, 800, 500, "M", 500 },
                    { 3, 220.00m, 800, 900, "L", 500 },
                    { 4, 300.00m, 900, 1800, "XL", 600 }
                });

            migrationBuilder.InsertData(
                table: "renters",
                columns: new[] { "Id", "PhoneNumber", "RegistrationDate" },
                values: new object[,]
                {
                    { 1, "+7 (916) 543-21-00", new DateTime(2026, 12, 1, 10, 0, 0, 0, DateTimeKind.Unspecified) },
                    { 2, "+7 (925) 111-22-33", new DateTime(2026, 12, 2, 14, 30, 0, 0, DateTimeKind.Unspecified) },
                    { 3, "+7 (903) 777-88-99", new DateTime(2026, 12, 3, 9, 15, 0, 0, DateTimeKind.Unspecified) }
                });

            migrationBuilder.InsertData(
                table: "cells",
                columns: new[] { "Id", "CellNumber", "CellTypeId", "LockerNumber", "Status", "WaitingHall" },
                values: new object[,]
                {
                    { 1, "101", 1, "Ш-1", "Свободна", "Зал ожидания № 1" },
                    { 2, "102", 1, "Ш-1", "Свободна", "Зал ожидания № 1" },
                    { 3, "201", 2, "Ш-2", "Занята", "Зал ожидания № 1" },
                    { 4, "202", 2, "Ш-2", "Свободна", "Зал ожидания № 1" },
                    { 5, "301", 3, "Ш-3", "Свободна", "Зал ожидания № 2" },
                    { 6, "302", 3, "Ш-3", "Задолженность", "Зал ожидания № 2" },
                    { 7, "401", 4, "Ш-4", "Свободна", "Зал ожидания № 2" },
                    { 8, "203", 2, "Ш-4", "Свободна", "Зал ожидания № 2" }
                });

            migrationBuilder.InsertData(
                table: "rental_sessions",
                columns: new[] { "Id", "CellId", "PlannedEndTime", "RenterId", "StartTime", "Status", "TotalCost" },
                values: new object[,]
                {
                    { 1, 3, new DateTime(2026, 12, 19, 12, 0, 0, 0, DateTimeKind.Unspecified), 1, new DateTime(2026, 12, 19, 8, 0, 0, 0, DateTimeKind.Unspecified), "Активна", 600.00m },
                    { 2, 1, new DateTime(2026, 12, 18, 13, 0, 0, 0, DateTimeKind.Unspecified), 2, new DateTime(2026, 12, 18, 10, 0, 0, 0, DateTimeKind.Unspecified), "Завершена", 300.00m }
                });

            migrationBuilder.InsertData(
                table: "access_receipts",
                columns: new[] { "Id", "ExpiresAt", "IssuedAt", "QrToken", "RentalSessionId" },
                values: new object[] { 1, new DateTime(2026, 12, 19, 12, 0, 0, 0, DateTimeKind.Unspecified), new DateTime(2026, 12, 19, 8, 1, 0, 0, DateTimeKind.Unspecified), "TR-2026-0001", 1 });

            migrationBuilder.InsertData(
                table: "payments",
                columns: new[] { "Id", "Amount", "OperationType", "PaymentDateTime", "RentalSessionId", "TransactionStatus" },
                values: new object[] { 1, 600.00m, "Первичная оплата", new DateTime(2026, 12, 19, 8, 1, 0, 0, DateTimeKind.Unspecified), 1, "Успешно" });

            migrationBuilder.CreateIndex(
                name: "IX_access_receipts_RentalSessionId",
                table: "access_receipts",
                column: "RentalSessionId",
                unique: true);

            migrationBuilder.CreateIndex(
                name: "IX_cells_CellTypeId",
                table: "cells",
                column: "CellTypeId");

            migrationBuilder.CreateIndex(
                name: "IX_payments_RentalSessionId",
                table: "payments",
                column: "RentalSessionId");

            migrationBuilder.CreateIndex(
                name: "IX_rental_sessions_CellId",
                table: "rental_sessions",
                column: "CellId");

            migrationBuilder.CreateIndex(
                name: "IX_rental_sessions_RenterId",
                table: "rental_sessions",
                column: "RenterId");

            migrationBuilder.CreateIndex(
                name: "IX_renters_PhoneNumber",
                table: "renters",
                column: "PhoneNumber",
                unique: true);
        }

        /// <inheritdoc />
        protected override void Down(MigrationBuilder migrationBuilder)
        {
            migrationBuilder.DropTable(
                name: "access_receipts");

            migrationBuilder.DropTable(
                name: "payments");

            migrationBuilder.DropTable(
                name: "rental_sessions");

            migrationBuilder.DropTable(
                name: "cells");

            migrationBuilder.DropTable(
                name: "renters");

            migrationBuilder.DropTable(
                name: "cell_types");
        }
    }
}
