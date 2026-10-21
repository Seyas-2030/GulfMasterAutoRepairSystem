using System;
using System.IO;
using Microsoft.Data.Sqlite;
using GulfMasters.Utils;

namespace GulfMasters.Database
{
    public static class DatabaseInitializer
    {
        private static string? _dbPath;

        public static string GetDatabasePath()
        {
            if (_dbPath == null)
            {
                string docPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                string dbFolder = Path.Combine(docPath, "GulfMasters", "Database");
                if (!Directory.Exists(dbFolder))
                {
                    Directory.CreateDirectory(dbFolder);
                }
                _dbPath = Path.Combine(dbFolder, "gulfmasters.db");
            }
            return _dbPath;
        }

        public static string GetConnectionString()
        {
            return $"Data Source={GetDatabasePath()}";
        }

        public static void Initialize()
        {
            string dbPath = GetDatabasePath();
            bool dbExists = File.Exists(dbPath);

            using (var connection = new SqliteConnection(GetConnectionString()))
            {
                connection.Open();

                // ⚡ HIGH-PERFORMANCE SQLITE PRAGMA OPTIMIZATIONS
                ExecuteNonQuery(connection, "PRAGMA journal_mode = WAL;");
                ExecuteNonQuery(connection, "PRAGMA synchronous = NORMAL;");
                ExecuteNonQuery(connection, "PRAGMA temp_store = MEMORY;");
                ExecuteNonQuery(connection, "PRAGMA cache_size = -64000;"); // 64 MB RAM cache
                ExecuteNonQuery(connection, "PRAGMA foreign_keys = ON;");

                // 1. Customers Table
                string customersTable = @"
                    CREATE TABLE IF NOT EXISTS Customers (
                        CustomerID   INTEGER PRIMARY KEY AUTOINCREMENT,
                        Name         TEXT    NOT NULL,
                        MobilePhone  TEXT    NOT NULL UNIQUE,
                        WorkPhone    TEXT,
                        OtherPhone   TEXT,
                        Address      TEXT,
                        TotalDebt    REAL    NOT NULL DEFAULT 0.0,
                        CreatedAt    TEXT    NOT NULL,
                        UpdatedAt    TEXT
                    );";
                ExecuteNonQuery(connection, customersTable);

                // 2. Vehicles Table
                string vehiclesTable = @"
                    CREATE TABLE IF NOT EXISTS Vehicles (
                        VehicleID    INTEGER PRIMARY KEY AUTOINCREMENT,
                        CustomerID   INTEGER NOT NULL REFERENCES Customers(CustomerID),
                        RegNo        TEXT,
                        Year         TEXT,
                        Make         TEXT,
                        Model        TEXT,
                        Color        TEXT,
                        LastOdometer TEXT
                    );";
                ExecuteNonQuery(connection, vehiclesTable);

                // 3. JobCards Table
                string jobCardsTable = @"
                    CREATE TABLE IF NOT EXISTS JobCards (
                        JobCardID       INTEGER PRIMARY KEY AUTOINCREMENT,
                        JobCardNo       TEXT    NOT NULL UNIQUE,
                        CustomerID      INTEGER NOT NULL REFERENCES Customers(CustomerID),
                        VehicleID       INTEGER NOT NULL REFERENCES Vehicles(VehicleID),
                        ArrivalTime     TEXT,
                        JobDate         TEXT    NOT NULL,
                        PickupTime      TEXT,
                        PickupPeriod    TEXT,
                        DropoffTime     TEXT,
                        DropoffPeriod   TEXT,
                        OdometerAtVisit TEXT,
                        Status          TEXT    NOT NULL DEFAULT 'In Progress',
                        CreatedAt       TEXT    NOT NULL,
                        CreatedBy       TEXT
                    );";
                ExecuteNonQuery(connection, jobCardsTable);

                // 4. JobCardRepairLines Table
                string repairLinesTable = @"
                    CREATE TABLE IF NOT EXISTS JobCardRepairLines (
                        LineID          INTEGER PRIMARY KEY AUTOINCREMENT,
                        JobCardID       INTEGER NOT NULL REFERENCES JobCards(JobCardID),
                        LineNumber      INTEGER NOT NULL,
                        ServiceDescription TEXT,
                        TechnicianName  TEXT
                    );";
                ExecuteNonQuery(connection, repairLinesTable);

                // 5. JobCardTechComments Table
                string techCommentsTable = @"
                    CREATE TABLE IF NOT EXISTS JobCardTechComments (
                        CommentID    INTEGER PRIMARY KEY AUTOINCREMENT,
                        JobCardID    INTEGER NOT NULL REFERENCES JobCards(JobCardID),
                        ServiceKey   TEXT    NOT NULL,
                        IsSelected   INTEGER NOT NULL DEFAULT 0,
                        Notes        TEXT
                    );";
                ExecuteNonQuery(connection, techCommentsTable);

                // 6. Invoices Table
                string invoicesTable = @"
                    CREATE TABLE IF NOT EXISTS Invoices (
                        InvoiceID     INTEGER PRIMARY KEY AUTOINCREMENT,
                        InvoiceNo     TEXT    NOT NULL UNIQUE,
                        JobCardID     INTEGER NOT NULL REFERENCES JobCards(JobCardID),
                        CustomerID    INTEGER NOT NULL REFERENCES Customers(CustomerID),
                        IsLocked      INTEGER NOT NULL DEFAULT 0,
                        LockedAt      TEXT,
                        LockedBy      TEXT,
                        SubTotal      REAL    NOT NULL DEFAULT 0.0,
                        LaborTotal    REAL    NOT NULL DEFAULT 0.0,
                        GrandTotal    REAL    NOT NULL DEFAULT 0.0,
                        PaidAmount    REAL    NOT NULL DEFAULT 0.0,
                        RemainingDebt REAL    NOT NULL DEFAULT 0.0,
                        PaymentMethod TEXT,
                        CreatedAt     TEXT    NOT NULL
                    );";
                ExecuteNonQuery(connection, invoicesTable);

                // 7. InvoiceLines Table
                string invoiceLinesTable = @"
                    CREATE TABLE IF NOT EXISTS InvoiceLines (
                        LineID            INTEGER PRIMARY KEY AUTOINCREMENT,
                        InvoiceID         INTEGER NOT NULL REFERENCES Invoices(InvoiceID),
                        Description       TEXT    NOT NULL,
                        Qty               REAL    NOT NULL DEFAULT 1.0,
                        UnitPrice         REAL    NOT NULL DEFAULT 0.0,
                        UnitCostPrice     REAL    NOT NULL DEFAULT 0.0,
                        DiscountAmount    REAL    NOT NULL DEFAULT 0.0,
                        DiscountNote      TEXT,
                        FinalLineTotal    REAL    NOT NULL DEFAULT 0.0,
                        IsManualOverride  INTEGER NOT NULL DEFAULT 0,
                        SourceServiceKey  TEXT,
                        Warranty          TEXT,
                        SortOrder         INTEGER NOT NULL DEFAULT 0
                    );";
                ExecuteNonQuery(connection, invoiceLinesTable);

                // Add Warranty column if upgrading an existing DB (migration guard)
                try
                {
                    ExecuteNonQuery(connection, "ALTER TABLE InvoiceLines ADD COLUMN Warranty TEXT;");
                }
                catch { /* Column already exists — safe to ignore */ }

                // 8. Parts Table
                string partsTable = @"
                    CREATE TABLE IF NOT EXISTS Parts (
                        PartID        INTEGER PRIMARY KEY AUTOINCREMENT,
                        PartNo        TEXT    NOT NULL UNIQUE,
                        Description   TEXT,
                        Category      TEXT,
                        Prefix        TEXT,
                        QtyInStock    REAL    NOT NULL DEFAULT 0.0,
                        CostPrice     REAL    NOT NULL DEFAULT 0.0,
                        SalePrice     REAL    NOT NULL DEFAULT 0.0,
                        Location      TEXT,
                        CarBrand      TEXT,
                        CarModel      TEXT,
                        LastSyncedAt  TEXT,
                        LastUpdatedAt TEXT
                    );";
                ExecuteNonQuery(connection, partsTable);
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS IX_Parts_Category_PartNo ON Parts(Category, PartNo);");



                // Inventory Cache Table
                string inventoryCacheTable = @"
CREATE TABLE IF NOT EXISTS InventoryCache (
    InventoryID    INTEGER PRIMARY KEY AUTOINCREMENT,
    PartNo         TEXT    NOT NULL UNIQUE,
    Description    TEXT,
    Category       TEXT,
    QtyInStock     REAL    NOT NULL DEFAULT 0.0,
    QtyReserved    REAL    NOT NULL DEFAULT 0.0,
    CostPrice      REAL    NOT NULL DEFAULT 0.0,
    SalePrice      REAL    NOT NULL DEFAULT 0.0,
    Location       TEXT,
    CarModel       TEXT,
    LastSync       TEXT,
    LastUpdated    TEXT
);";

                ExecuteNonQuery(connection, inventoryCacheTable);

                string inventoryCatalogTable = @"
CREATE TABLE IF NOT EXISTS InventoryCatalog (
    CatalogItemID    INTEGER PRIMARY KEY AUTOINCREMENT,
    Category         TEXT NOT NULL,
    DepartmentOrder  INTEGER NOT NULL,
    ItemOrder        INTEGER NOT NULL,
    PartNo           TEXT NOT NULL,
    QtyInStock       REAL NOT NULL DEFAULT 0.0,
    SalePrice        REAL NOT NULL DEFAULT 0.0,
    CostPrice        REAL NOT NULL DEFAULT 0.0,
    Location         TEXT,
    CarModel         TEXT,
    BoxLabel         TEXT
);";
                ExecuteNonQuery(connection, inventoryCatalogTable);
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS IX_InventoryCatalog_Order ON InventoryCatalog(DepartmentOrder, ItemOrder, CatalogItemID);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS IX_InventoryCatalog_Category ON InventoryCatalog(Category, ItemOrder, CatalogItemID);");

                try
                {
                    ExecuteNonQuery(connection,
                        "ALTER TABLE InventoryCache ADD COLUMN QtyReserved REAL NOT NULL DEFAULT 0.0;");
                }
                catch
                {
                    // العمود موجود
                }

                try
                {
                    ExecuteNonQuery(connection,
                        "ALTER TABLE InventoryCache ADD COLUMN LastUpdated TEXT;");
                }
                catch
                {
                    // العمود موجود
                }

                // 9. Payments Table
                string paymentsTable = @"
                    CREATE TABLE IF NOT EXISTS Payments (
                        PaymentID    INTEGER PRIMARY KEY AUTOINCREMENT,
                        CustomerID   INTEGER NOT NULL REFERENCES Customers(CustomerID),
                        InvoiceID    INTEGER REFERENCES Invoices(InvoiceID),
                        Amount       REAL    NOT NULL,
                        PaymentType  TEXT    NOT NULL,
                        ReceivedBy   TEXT,
                        ReceivedAt   TEXT    NOT NULL,
                        Notes        TEXT
                    );";
                ExecuteNonQuery(connection, paymentsTable);

                // 10. AuditTrail Table
                string auditTrailTable = @"
                    CREATE TABLE IF NOT EXISTS AuditTrail (
                        AuditID      INTEGER PRIMARY KEY AUTOINCREMENT,
                        ActionType   TEXT    NOT NULL,
                        EntityType   TEXT,
                        EntityID     INTEGER,
                        Description  TEXT,
                        OldValue     TEXT,
                        NewValue     TEXT,
                        UserName     TEXT,
                        IPAddress    TEXT,
                        Timestamp    TEXT    NOT NULL
                    );";
                ExecuteNonQuery(connection, auditTrailTable);

                // 11. Users Table
                string usersTable = @"
                    CREATE TABLE IF NOT EXISTS Users (
                        UserID       INTEGER PRIMARY KEY AUTOINCREMENT,
                        Username     TEXT    NOT NULL UNIQUE,
                        PasswordHash TEXT    NOT NULL,
                        Role         TEXT    NOT NULL DEFAULT 'Employee',
                        IsActive     INTEGER NOT NULL DEFAULT 1
                    );";
                ExecuteNonQuery(connection, usersTable);

                // 12. Settings Table (key-value store)
                string settingsTable = @"
                    CREATE TABLE IF NOT EXISTS Settings (
                        Key   TEXT PRIMARY KEY,
                        Value TEXT
                    );";
                ExecuteNonQuery(connection, settingsTable);

                // 13. PartReturns Table — tracks every return/refund transaction
                string partReturnsTable = @"
                    CREATE TABLE IF NOT EXISTS PartReturns (
                        ReturnID      INTEGER PRIMARY KEY AUTOINCREMENT,
                        InvoiceID     INTEGER REFERENCES Invoices(InvoiceID),
                        InvoiceNo     TEXT    NOT NULL DEFAULT '',
                        CustomerID    INTEGER NOT NULL REFERENCES Customers(CustomerID),
                        PartID        INTEGER REFERENCES Parts(PartID),
                        PartNo        TEXT    NOT NULL,
                        LineID        INTEGER REFERENCES InvoiceLines(LineID),
                        QtyReturned   REAL    NOT NULL DEFAULT 1.0,
                        UnitPrice     REAL    NOT NULL DEFAULT 0.0,
                        RefundAmount  REAL    NOT NULL DEFAULT 0.0,
                        RefundType    TEXT    NOT NULL DEFAULT 'Cash',
                        ProcessedBy   TEXT,
                        ProcessedAt   TEXT    NOT NULL,
                        Notes         TEXT
                    );";
                ExecuteNonQuery(connection, partReturnsTable);

                // Migration guard — add LineID if upgrading an existing DB
                try
                {
                    ExecuteNonQuery(connection, "ALTER TABLE PartReturns ADD COLUMN LineID INTEGER;");
                }
                catch { /* Column already exists */ }

                // ⚡ HIGH-PERFORMANCE COVERING INDEXES
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_customers_mobile ON Customers(MobilePhone);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_vehicles_customer ON Vehicles(CustomerID);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_jobcards_customer ON JobCards(CustomerID);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_jobcards_status ON JobCards(Status);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_invoices_customer ON Invoices(CustomerID);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_invoices_locked ON Invoices(IsLocked);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_invoicelines_invoice ON InvoiceLines(InvoiceID);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_partreturns_invoice ON PartReturns(InvoiceID);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_partreturns_customer ON PartReturns(CustomerID);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_inventory_partno ON InventoryCatalog(PartNo);");
                ExecuteNonQuery(connection, "CREATE INDEX IF NOT EXISTS idx_parts_partno ON Parts(PartNo);");

                // Seed Default Employee User
                SeedDefaultEmployee(connection);
            }
        }

        // ---------------------------------------------------------------
        // Settings helpers
        // ---------------------------------------------------------------
        public static string? GetSetting(string key)
        {
            using var conn = new SqliteConnection(GetConnectionString());
            conn.Open();
            using var cmd = new SqliteCommand("SELECT Value FROM Settings WHERE Key = @k;", conn);
            cmd.Parameters.AddWithValue("@k", key);
            return cmd.ExecuteScalar() as string;
        }

        public static void SetSetting(string key, string value)
        {
            using var conn = new SqliteConnection(GetConnectionString());
            conn.Open();
            using var cmd = new SqliteCommand(
                "INSERT INTO Settings(Key, Value) VALUES(@k, @v) " +
                "ON CONFLICT(Key) DO UPDATE SET Value = excluded.Value;", conn);
            cmd.Parameters.AddWithValue("@k", key);
            cmd.Parameters.AddWithValue("@v", value);
            cmd.ExecuteNonQuery();
        }

        private static void ExecuteNonQuery(SqliteConnection connection, string query)
        {
            using (var command = new SqliteCommand(query, connection))
            {
                command.ExecuteNonQuery();
            }
        }

        private static void SeedDefaultEmployee(SqliteConnection connection)
        {
            string checkUserQuery = "SELECT COUNT(*) FROM Users WHERE Username = 'Employee';";
            long count = 0;
            using (var command = new SqliteCommand(checkUserQuery, connection))
            {
                count = (long)command.ExecuteScalar()!;
            }

            if (count == 0)
            {
                string empHash = SecurityHelper.HashPassword("Employee");
                string insertEmpQuery = @"
                    INSERT INTO Users (Username, PasswordHash, Role, IsActive)
                    VALUES ('Employee', @hash, 'Employee', 1);";

                using (var command = new SqliteCommand(insertEmpQuery, connection))
                {
                    command.Parameters.AddWithValue("@hash", empHash);
                    command.ExecuteNonQuery();
                }
            }
        }
    }
}
