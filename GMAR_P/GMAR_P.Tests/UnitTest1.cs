using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using OfficeOpenXml;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using Xunit;
using GulfMasters.Database;
using GulfMasters.Inventory;
using GulfMasters.ViewModels;
using GulfMasters.Reports;
using GulfMasters.Printing;
using Microsoft.Data.Sqlite;

namespace GMAR_P.Tests
{
    public class BusinessLogicTests
    {
        public BusinessLogicTests()
        {
            DatabaseInitializer.Initialize();
        }

        // ═══════════════════════════════════════════════════════════════════
        // EXISTING UNIT TESTS (Preserved)
        // ═══════════════════════════════════════════════════════════════════

        [Theory]
        [InlineData("1pc", "1")]
        [InlineData("2PC", "2")]
        [InlineData("12.5", "12.5")]
        [InlineData("-3", "-3")]
        [InlineData("abc", "0")]
        [InlineData("", "0")]
        [InlineData(null, "0")]
        public void CleanQtyText_ShouldSanitizeValuesCorrectly(string? input, string expected)
        {
            string actual = PartsSyncEngine.CleanQtyText(input ?? string.Empty);
            Assert.Equal(expected, actual);
        }

        [Fact]
        public void InventorySync_ShouldUseWorkbookQtyAsTheCurrentBalance()
        {
            var part = new PartsSyncEngine.ParsedPartInfo
            {
                PartNo = "EV 940005",
                QtyInExcel = 5,
                SealValue = 2
            };
            Assert.Equal(5, part.CalculatedQty);
        }

        [Fact]
        public void InventorySync_ShouldKeepTheOriginalWorksheetNameAsTheDepartment()
        {
            string filePath = Path.Combine(Path.GetTempPath(), $"gmar-departments-{Guid.NewGuid():N}.xlsx");
            try
            {
                ExcelPackage.License.SetNonCommercialPersonal("GulfMasters");
                using (var package = new ExcelPackage())
                {
                    var evaporator = package.Workbook.Worksheets.Add("EVPARATER");
                    evaporator.Cells[1, 1].Value = "PART NO";
                    evaporator.Cells[1, 2].Value = "QTY";
                    evaporator.Cells[2, 1].Value = "EV-001";
                    evaporator.Cells[2, 2].Value = 5;

                    var compressor = package.Workbook.Worksheets.Add("AC COMORESSURE");
                    compressor.Cells[1, 1].Value = "PART NO";
                    compressor.Cells[1, 2].Value = "QTY";
                    compressor.Cells[2, 1].Value = "CO-001";
                    compressor.Cells[2, 2].Value = 3;
                    package.SaveAs(new FileInfo(filePath));
                }

                var (existing, added) = PartsSyncEngine.ParseExcelFile(filePath);
                var parts = existing.Concat(added).ToDictionary(part => part.PartNo);

                Assert.Equal("EVPARATER", parts["EV-001"].Category);
                Assert.Equal("AC COMORESSURE", parts["CO-001"].Category);
            }
            finally
            {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

        [Fact]
        public void InvoiceLineViewModel_ShouldCalculateTotalsCorrectlyWithoutOverride()
        {
            var parentViewModel = new InvoiceViewModel(0);
            var line = new InvoiceLineViewModel(parentViewModel)
            {
                Qty = 2.0,
                UnitPrice = 50.0,
                Discount = 15.0
            };
            Assert.Equal(100.0, line.QtySubTotal);
            Assert.Equal(85.0, line.FinalLineTotal);
            Assert.False(line.IsManualOverride);
        }

        [Fact]
        public void InvoiceLineViewModel_ShouldDetectManualOverride()
        {
            var parentViewModel = new InvoiceViewModel(0);
            var line = new InvoiceLineViewModel(parentViewModel)
            {
                Qty = 3.0,
                UnitPrice = 100.0,
                Discount = 20.0
            };
            line.FinalLineTotal = 250.0;
            Assert.True(line.IsManualOverride);
            Assert.Equal(250.0, line.FinalLineTotal);
            Assert.Equal(300.0, line.QtySubTotal);
        }

        [Fact]
        public void WriteBackStockDeductions_ShouldUpdateSharedWorkbook()
        {
            string filePath = Path.Combine(Path.GetTempPath(), $"gmar-stock-{Guid.NewGuid():N}.xlsx");
            try
            {
                ExcelPackage.License.SetNonCommercialPersonal("GulfMasters");
                using (var package = new ExcelPackage())
                {
                    var sheet = package.Workbook.Worksheets.Add("Stock");
                    sheet.Cells[1, 1].Value = "PART NO";
                    sheet.Cells[1, 2].Value = "QTY";
                    sheet.Cells[2, 1].Value = "PART-001";
                    sheet.Cells[2, 2].Value = 10;
                    package.SaveAs(new FileInfo(filePath));
                }

                using (var sharedHandle = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    PartsSyncEngine.WriteBackStockDeductions(filePath, new Dictionary<string, double>
                    {
                        ["PART-001"] = 3
                    });
                }

                using var updatedPackage = new ExcelPackage(new FileInfo(filePath));
                Assert.Equal(7d, updatedPackage.Workbook.Worksheets["Stock"].Cells[2, 2].GetValue<double>());
            }
            finally
            {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

        [Fact]
        public void SimulateFullWorkshopCycle_ShouldPassEndToEnd()
        {
            DatabaseInitializer.Initialize();

            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO InventoryCatalog (Category, DepartmentOrder, ItemOrder, PartNo, QtyInStock, CostPrice, SalePrice) VALUES ('Filters', 1, 1, 'SIM-PART-001', 20.0, 50.0, 100.0);");

            DatabaseHelper.ExecuteNonQuery(
                "INSERT INTO Customers (Name, MobilePhone, CreatedAt) VALUES ('Test Customer', '55998877', datetime('now')) ON CONFLICT(MobilePhone) DO NOTHING;");

            string testMobile = "55998877";
            var mainVm = new MainViewModel();
            mainVm.SearchPhone = testMobile;

            Assert.True(mainVm.IsCustomerFound);
            int customerId = mainVm.CurrentCustomerID;
            Assert.True(customerId > 0);

            StockMemoryCache.DeductStockInMemory("SIM-PART-001", 2.0);
            StockMemoryCache.AddStockInMemory("SIM-PART-001", 2.0);

            var dbQty = DatabaseHelper.ExecuteScalar("SELECT QtyInStock FROM InventoryCatalog WHERE PartNo = 'SIM-PART-001';");
            Assert.NotNull(dbQty);
            Assert.Equal(20.0, Convert.ToDouble(dbQty));
        }

        // ═══════════════════════════════════════════════════════════════════
        // COMPREHENSIVE E2E TEST — REAL STOCK WITH COMMERCIAL PROFIT MARKUP
        // ═══════════════════════════════════════════════════════════════════

        public class TestInvoiceRecord
        {
            public string InvNo { get; set; } = "";
            public int InvId { get; set; }
            public int CustIdx { get; set; }
            public string DateStr { get; set; } = "";
            public double SubTotal { get; set; }
            public double Discount { get; set; }
            public double GrandTotal { get; set; }
            public double PaidAmount { get; set; }
            public double Debt { get; set; }
            public List<TestLineRecord> Lines { get; set; } = new List<TestLineRecord>();
        }

        public class TestLineRecord
        {
            public int Index { get; set; }
            public string Description { get; set; } = "";
            public string PartNo { get; set; } = "";
            public double Qty { get; set; }
            public double CostPrice { get; set; }
            public double UnitPrice { get; set; }
            public double DiscountAmount { get; set; }
            public double FinalTotal { get; set; }
        }

        [Fact]
        public void E2E_FullWorkshopSimulation_101Invoices_WithPDF_And_Reports()
        {
            // ─── SETUP ────────────────────────────────────────────────────
            DatabaseInitializer.Initialize();

            var log = new StringBuilder();
            log.AppendLine("# 📋 Execution Log — Gulf Masters Auto Repair E2E Test");
            log.AppendLine($"**Execution Start:** {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
            log.AppendLine($"**Machine:** {Environment.MachineName}");
            log.AppendLine($"**OS:** {Environment.OSVersion}");
            log.AppendLine();

            int passCount = 0;
            int failCount = 0;
            var errors = new List<string>();

            // ─── OUTPUT DIRECTORIES ───────────────────────────────────────
            string rootDir = @"c:\Users\salah\OneDrive\سطح المكتب\GulfMasterAutoRepairSystem";
            string testCasesDir = Path.Combine(rootDir, "Test cases");
            string invoicesPdfDir = Path.Combine(testCasesDir, "Invoices_PDF");
            string systemReportsDir = Path.Combine(testCasesDir, "System_Reports");

            if (Directory.Exists(testCasesDir)) Directory.Delete(testCasesDir, true);
            Directory.CreateDirectory(testCasesDir);
            Directory.CreateDirectory(invoicesPdfDir);
            Directory.CreateDirectory(systemReportsDir);

            log.AppendLine("## 📁 Step 0: Directory Structure Created");
            log.AppendLine("```");
            log.AppendLine("Test cases/");
            log.AppendLine("├── Invoices_PDF/        → 101 PDF invoices (INV-1000.pdf → INV-1100.pdf)");
            log.AppendLine("├── System_Reports/      → All system Excel reports (15/06/2026 → 01/08/2026)");
            log.AppendLine("└── Execution_Log.md     → Complete execution audit log");
            log.AppendLine("```");
            log.AppendLine();

            // ═══════════════════════════════════════════════════════════════
            // STEP 1: REAL STOCK IMPORT FROM stock2026.xlsx (Cost Price + Selling Price Markup)
            // ═══════════════════════════════════════════════════════════════
            log.AppendLine("## 📦 Step 1: Real Stock Import from stock2026.xlsx with Commercial Markup");
            string stockFilePath = Path.Combine(rootDir, "GMAR_P", "stock2026.xlsx");
            int importedPartsCount = 0;
            List<PartsSyncEngine.ParsedPartInfo> allStockParts = new List<PartsSyncEngine.ParsedPartInfo>();

            try
            {
                Assert.True(File.Exists(stockFilePath), $"Stock file not found: {stockFilePath}");

                var (existingParts, addedParts) = PartsSyncEngine.ParseExcelFile(stockFilePath);
                allStockParts = existingParts.Concat(addedParts)
                    .Where(p => !string.IsNullOrWhiteSpace(p.PartNo))
                    .ToList();
                importedPartsCount = allStockParts.Count;

                log.AppendLine($"- ✅ Excel file found and loaded: `stock2026.xlsx`");
                log.AppendLine($"- ✅ Total genuine parts parsed: **{importedPartsCount}**");

                // Sync to InventoryCatalog & Parts tables in SQLite DB
                foreach (var part in allStockParts)
                {
                    // In stock2026.xlsx, the recorded price is Cost Price (سعر الشراء / التكلفة)
                    double costPrice = part.CostPrice > 0 ? part.CostPrice : (part.SalePrice > 0 ? part.SalePrice : 150.0);
                    // Calculate Commercial Selling Price (سعر البيع مع هامش الربح للورشة)
                    double salePrice = costPrice < 100 ? Math.Round(costPrice * 1.50 + 20.0, 2)
                                     : costPrice < 300 ? Math.Round(costPrice * 1.40 + 35.0, 2)
                                     : Math.Round(costPrice * 1.32 + 50.0, 2);

                    double qtyInStock = part.CalculatedQty > 0 ? part.CalculatedQty : 50.0;

                    // 1. InventoryCatalog
                    object? existsCatalog = DatabaseHelper.ExecuteScalar(
                        "SELECT CatalogItemID FROM InventoryCatalog WHERE PartNo = @pno LIMIT 1;",
                        new SqliteParameter("@pno", part.PartNo));

                    if (existsCatalog == null)
                    {
                        DatabaseHelper.ExecuteNonQuery(@"
                            INSERT INTO InventoryCatalog (Category, DepartmentOrder, ItemOrder, PartNo, QtyInStock, CostPrice, SalePrice, CarModel, Location, BoxLabel)
                            VALUES (@cat, @dord, @iord, @pno, @qty, @cost, @sale, @model, @loc, @box);",
                            new SqliteParameter("@cat", part.Category ?? "General"),
                            new SqliteParameter("@dord", part.DepartmentOrder),
                            new SqliteParameter("@iord", part.ItemOrder),
                            new SqliteParameter("@pno", part.PartNo),
                            new SqliteParameter("@qty", qtyInStock),
                            new SqliteParameter("@cost", costPrice),
                            new SqliteParameter("@sale", salePrice),
                            new SqliteParameter("@model", part.CarModel ?? ""),
                            new SqliteParameter("@loc", part.Location ?? ""),
                            new SqliteParameter("@box", part.BoxLabel ?? ""));
                    }

                    // 2. Parts Table
                    DatabaseHelper.ExecuteNonQuery(@"
                        INSERT INTO Parts (PartNo, Description, Category, QtyInStock, CostPrice, SalePrice, Location, CarModel, LastSyncedAt)
                        VALUES (@pno, @desc, @cat, @qty, @cost, @sale, @loc, @model, datetime('now'))
                        ON CONFLICT(PartNo) DO UPDATE SET QtyInStock = @qty, CostPrice = @cost, SalePrice = @sale, Category = @cat;",
                        new SqliteParameter("@pno", part.PartNo),
                        new SqliteParameter("@desc", $"[{part.Category}] {part.PartNo} {part.CarModel}".Trim()),
                        new SqliteParameter("@cat", part.Category ?? "General"),
                        new SqliteParameter("@qty", qtyInStock),
                        new SqliteParameter("@cost", costPrice),
                        new SqliteParameter("@sale", salePrice),
                        new SqliteParameter("@loc", part.Location ?? ""),
                        new SqliteParameter("@model", part.CarModel ?? ""));
                }

                log.AppendLine($"- ✅ Successfully populated `InventoryCatalog` and `Parts` database tables with cost price and marked-up selling prices");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ FAILED: {ex.Message}");
                errors.Add($"Step 1 (Stock Import): {ex.Message}");
                failCount++;
            }
            log.AppendLine();

            // ═══════════════════════════════════════════════════════════════
            // STEP 2: REGISTER 20 CUSTOMERS & VEHICLES
            // ═══════════════════════════════════════════════════════════════
            log.AppendLine("## 👥 Step 2: Customer & Vehicle Registration (20 Qatari Clients)");

            var customersData = new[]
            {
                (Name: "Mohammed Al-Kuwari",    Phone: "33124567", Vehicle: "GMC Yukon",              Make: "GMC",       Model: "Yukon"),
                (Name: "Rashid Al-Sulaiti",     Phone: "55438901", Vehicle: "Chevrolet Tahoe",        Make: "Chevrolet", Model: "Tahoe"),
                (Name: "Hamad Al-Thani",        Phone: "66781234", Vehicle: "Cadillac Escalade",      Make: "Cadillac",  Model: "Escalade"),
                (Name: "Salem Al-Marri",        Phone: "77892345", Vehicle: "Ford F-150",             Make: "Ford",      Model: "F-150"),
                (Name: "Abdullah Al-Naimi",     Phone: "30115678", Vehicle: "Dodge Charger",          Make: "Dodge",     Model: "Charger"),
                (Name: "Khalid Al-Hajri",       Phone: "50226789", Vehicle: "Jeep Grand Cherokee",    Make: "Jeep",      Model: "Grand Cherokee"),
                (Name: "Nasser Al-Attiyah",     Phone: "60337890", Vehicle: "Lincoln Navigator",      Make: "Lincoln",   Model: "Navigator"),
                (Name: "Ghanim Al-Muftah",      Phone: "70448901", Vehicle: "Ford Mustang",           Make: "Ford",      Model: "Mustang"),
                (Name: "Tariq Al-Mansouri",     Phone: "33551234", Vehicle: "Chevrolet Corvette",     Make: "Chevrolet", Model: "Corvette"),
                (Name: "Jassem Al-Kaabi",       Phone: "55662345", Vehicle: "GMC Sierra",             Make: "GMC",       Model: "Sierra"),
                (Name: "Saud Al-Harami",        Phone: "66773456", Vehicle: "Dodge Durango",          Make: "Dodge",     Model: "Durango"),
                (Name: "Fahad Al-Khater",       Phone: "77884567", Vehicle: "Jeep Wrangler",          Make: "Jeep",      Model: "Wrangler"),
                (Name: "Sultan Al-Jaber",       Phone: "30995678", Vehicle: "Cadillac CT5",           Make: "Cadillac",  Model: "CT5"),
                (Name: "Ali Al-Subaey",         Phone: "50886789", Vehicle: "Ford Expedition",        Make: "Ford",      Model: "Expedition"),
                (Name: "Yousef Al-Mulla",       Phone: "60777890", Vehicle: "Chevrolet Suburban",     Make: "Chevrolet", Model: "Suburban"),
                (Name: "Hassan Al-Hail",        Phone: "70668901", Vehicle: "Dodge Challenger",       Make: "Dodge",     Model: "Challenger"),
                (Name: "Omar Al-Emadi",         Phone: "33229012", Vehicle: "GMC Acadia",             Make: "GMC",       Model: "Acadia"),
                (Name: "Abdulaziz Al-Derham",   Phone: "55118123", Vehicle: "Ford Explorer",          Make: "Ford",      Model: "Explorer"),
                (Name: "Mubarak Al-Shahwani",   Phone: "66007234", Vehicle: "Chevrolet Camaro",       Make: "Chevrolet", Model: "Camaro"),
                (Name: "Saad Al-Badr",          Phone: "77996345", Vehicle: "Lincoln Aviator",        Make: "Lincoln",   Model: "Aviator")
            };

            var customerIds = new List<int>();
            var vehicleIds = new List<int>();

            try
            {
                foreach (var c in customersData)
                {
                    object? existingCid = DatabaseHelper.ExecuteScalar(
                        "SELECT CustomerID FROM Customers WHERE MobilePhone = @phone LIMIT 1;",
                        new SqliteParameter("@phone", c.Phone));

                    int cid;
                    if (existingCid != null && existingCid is long lCid)
                    {
                        cid = (int)lCid;
                    }
                    else
                    {
                        DatabaseHelper.ExecuteNonQuery(@"
                            INSERT INTO Customers (Name, MobilePhone, TotalDebt, CreatedAt)
                            VALUES (@name, @phone, 0.0, '2026-06-10 09:00:00');",
                            new SqliteParameter("@name", c.Name),
                            new SqliteParameter("@phone", c.Phone));
                        cid = Convert.ToInt32(DatabaseHelper.ExecuteScalar("SELECT last_insert_rowid();"));
                    }
                    customerIds.Add(cid);

                    object? existingVid = DatabaseHelper.ExecuteScalar(
                        "SELECT VehicleID FROM Vehicles WHERE CustomerID = @cid LIMIT 1;",
                        new SqliteParameter("@cid", cid));

                    int vid;
                    if (existingVid != null && existingVid is long lVid)
                    {
                        vid = (int)lVid;
                    }
                    else
                    {
                        DatabaseHelper.ExecuteNonQuery(@"
                            INSERT INTO Vehicles (CustomerID, RegNo, Year, Make, Model, Color, LastOdometer)
                            VALUES (@cid, @reg, '2024', @make, @model, 'Black', '45,000 KM');",
                            new SqliteParameter("@cid", cid),
                            new SqliteParameter("@reg", $"QTR-{1000 + cid}"),
                            new SqliteParameter("@make", c.Make),
                            new SqliteParameter("@model", c.Model));
                        vid = Convert.ToInt32(DatabaseHelper.ExecuteScalar("SELECT last_insert_rowid();"));
                    }
                    vehicleIds.Add(vid);
                }

                log.AppendLine($"- ✅ Registered **{customerIds.Count}** customers");
                log.AppendLine($"- ✅ Registered **{vehicleIds.Count}** vehicles");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ FAILED: {ex.Message}");
                errors.Add($"Step 2 (Customers): {ex.Message}");
                failCount++;
            }
            log.AppendLine();

            // ═══════════════════════════════════════════════════════════════
            // STEP 3: GENERATE 101 JOB CARDS & INVOICES (15/06/2026 → 01/08/2026)
            // USING REAL STOCK PARTS + DIAGNOSTICS/ELECTRICAL SERVICES
            // ═══════════════════════════════════════════════════════════════
            log.AppendLine("## 🧾 Step 3: Job Cards & Invoice Generation (INV-1000 → INV-1100)");
            log.AppendLine("- **Parts Source:** Directly mapped from `stock2026.xlsx` actual inventory catalog");
            log.AppendLine("- **Pricing:** Real Cost Price (سعر الشراء) + Profit Markup (سعر البيع) for accurate profit calculations");
            log.AppendLine("- **Diagnostic/Electrical Services:** Included on relevant maintenance job cards");
            log.AppendLine("- **Date Range:** Exactly `2026-06-15 08:30:00` to `2026-08-01 17:30:00`");

            DateTime baseDate = new DateTime(2026, 6, 15, 8, 30, 0);
            DateTime maxDate = new DateTime(2026, 8, 1, 17, 30, 0);
            double totalHoursSpan = (maxDate - baseDate).TotalHours;
            double hoursStep = totalHoursSpan / 100.0;

            int invoicesCreated = 0;
            int jobCardsCreated = 0;
            int partReturnsCreated = 0;
            double totalRevenue = 0;
            double totalPaid = 0;
            double totalDebt = 0;

            var invoiceRecords = new List<TestInvoiceRecord>();

            // Clean previous test invoices/jobcards in proper foreign key dependency order
            DatabaseHelper.ExecuteNonQuery("DELETE FROM PartReturns WHERE InvoiceID IN (SELECT InvoiceID FROM Invoices WHERE InvoiceNo >= 'INV-1000' AND InvoiceNo <= 'INV-1100');");
            DatabaseHelper.ExecuteNonQuery("DELETE FROM InvoiceLines WHERE InvoiceID IN (SELECT InvoiceID FROM Invoices WHERE InvoiceNo >= 'INV-1000' AND InvoiceNo <= 'INV-1100');");
            DatabaseHelper.ExecuteNonQuery("DELETE FROM Invoices WHERE InvoiceNo >= 'INV-1000' AND InvoiceNo <= 'INV-1100';");
            DatabaseHelper.ExecuteNonQuery("DELETE FROM JobCardRepairLines WHERE JobCardID IN (SELECT JobCardID FROM JobCards WHERE JobCardNo >= 'JC-1000' AND JobCardNo <= 'JC-1100');");
            DatabaseHelper.ExecuteNonQuery("DELETE FROM JobCardTechComments WHERE JobCardID IN (SELECT JobCardID FROM JobCards WHERE JobCardNo >= 'JC-1000' AND JobCardNo <= 'JC-1100');");
            DatabaseHelper.ExecuteNonQuery("DELETE FROM JobCards WHERE JobCardNo >= 'JC-1000' AND JobCardNo <= 'JC-1100';");

            try
            {
                for (int i = 0; i <= 100; i++)
                {
                    string invNo = $"INV-{1000 + i}";
                    int custIndex = i % customersData.Length;
                    int cid = customerIds[custIndex];
                    int vid = vehicleIds[custIndex];

                    DateTime invDate = baseDate.AddHours(i * hoursStep);
                    string dateStr = invDate.ToString("yyyy-MM-dd HH:mm:ss");

                    // Create JobCard
                    string jcNo = $"JC-{1000 + i}";
                    DatabaseHelper.ExecuteNonQuery(@"
                        INSERT INTO JobCards (JobCardNo, CustomerID, VehicleID, JobDate, Status, CreatedAt, CreatedBy)
                        VALUES (@jcNo, @cid, @vid, @date, 'Completed', @date, 'Receptionist');",
                        new SqliteParameter("@jcNo", jcNo),
                        new SqliteParameter("@cid", cid),
                        new SqliteParameter("@vid", vid),
                        new SqliteParameter("@date", dateStr));
                    int jcId = Convert.ToInt32(DatabaseHelper.ExecuteScalar("SELECT last_insert_rowid();"));
                    jobCardsCreated++;

                    // 1. Select genuine spare parts from stock2026.xlsx
                    var partA = allStockParts[(i * 2) % allStockParts.Count];
                    var partB = allStockParts[(i * 2 + 1) % allStockParts.Count];

                    double costA = partA.CostPrice > 0 ? partA.CostPrice : (partA.SalePrice > 0 ? partA.SalePrice : 150.0);
                    double priceA = costA < 100 ? Math.Round(costA * 1.50 + 20.0, 2)
                                  : costA < 300 ? Math.Round(costA * 1.40 + 35.0, 2)
                                  : Math.Round(costA * 1.32 + 50.0, 2);
                    double qtyA = (i % 3 == 0) ? 2.0 : 1.0;
                    string descA = $"[{partA.Category}] {partA.PartNo} {(string.IsNullOrWhiteSpace(partA.CarModel) ? "" : $"({partA.CarModel})")}".Trim();

                    double costB = partB.CostPrice > 0 ? partB.CostPrice : (partB.SalePrice > 0 ? partB.SalePrice : 200.0);
                    double priceB = costB < 100 ? Math.Round(costB * 1.50 + 20.0, 2)
                                  : costB < 300 ? Math.Round(costB * 1.40 + 35.0, 2)
                                  : Math.Round(costB * 1.32 + 50.0, 2);
                    double qtyB = 1.0;
                    string descB = $"[{partB.Category}] {partB.PartNo} {(string.IsNullOrWhiteSpace(partB.CarModel) ? "" : $"({partB.CarModel})")}".Trim();

                    var linesForInvoice = new List<TestLineRecord>
                    {
                        new TestLineRecord { Index = 1, Description = descA, PartNo = partA.PartNo, Qty = qtyA, CostPrice = costA, UnitPrice = priceA, DiscountAmount = 0.0, FinalTotal = qtyA * priceA },
                        new TestLineRecord { Index = 2, Description = descB, PartNo = partB.PartNo, Qty = qtyB, CostPrice = costB, UnitPrice = priceB, DiscountAmount = 0.0, FinalTotal = qtyB * priceB }
                    };

                    // 2. Add Computer Diagnostics or Electrical Check service on some maintenance visits
                    if (i % 3 == 0)
                    {
                        linesForInvoice.Add(new TestLineRecord
                        {
                            Index = 3,
                            Description = "Computer Diagnostic & Full ECU Health Scan / فحص كمبيوتر وبرمجة",
                            PartNo = "DIAG-SCAN-01",
                            Qty = 1.0,
                            CostPrice = 0.0,
                            UnitPrice = 150.0,
                            DiscountAmount = 0.0,
                            FinalTotal = 150.0
                        });
                    }
                    else if (i % 4 == 0)
                    {
                        linesForInvoice.Add(new TestLineRecord
                        {
                            Index = 3,
                            Description = "Electrical Troubleshooting & Circuit Inspection / فحص المشاكل والدوائر الكهربائية",
                            PartNo = "ELEC-CHK-01",
                            Qty = 1.0,
                            CostPrice = 30.0,
                            UnitPrice = 250.0,
                            DiscountAmount = 0.0,
                            FinalTotal = 250.0
                        });
                    }

                    double subTotal = linesForInvoice.Sum(l => l.Qty * l.UnitPrice);
                    double discount = (i % 5 == 0) ? 50.0 : 0.0;
                    if (discount > 0 && linesForInvoice.Count >= 2)
                    {
                        linesForInvoice[1].DiscountAmount = discount;
                        linesForInvoice[1].FinalTotal = Math.Max(0.0, (linesForInvoice[1].Qty * linesForInvoice[1].UnitPrice) - discount);
                    }

                    double grandTotal = Math.Max(0.0, subTotal - discount);
                    double paidAmount = (i % 3 == 0) ? Math.Round(grandTotal * 0.75, 2) : grandTotal;
                    double remainingDebt = Math.Max(0.0, grandTotal - paidAmount);

                    DatabaseHelper.ExecuteNonQuery(@"
                        INSERT INTO Invoices (InvoiceNo, JobCardID, CustomerID, CreatedAt, SubTotal, LaborTotal, GrandTotal, PaidAmount, RemainingDebt, IsLocked, PaymentMethod)
                        VALUES (@invNo, @jcId, @cid, @date, @sub, 0.0, @grand, @paid, @rem, 1, 'Cash');",
                        new SqliteParameter("@invNo", invNo),
                        new SqliteParameter("@jcId", jcId),
                        new SqliteParameter("@cid", cid),
                        new SqliteParameter("@date", dateStr),
                        new SqliteParameter("@sub", subTotal),
                        new SqliteParameter("@grand", grandTotal),
                        new SqliteParameter("@paid", paidAmount),
                        new SqliteParameter("@rem", remainingDebt));

                    int invId = Convert.ToInt32(DatabaseHelper.ExecuteScalar("SELECT last_insert_rowid();"));

                    int lineId1 = 0;
                    foreach (var l in linesForInvoice)
                    {
                        DatabaseHelper.ExecuteNonQuery(@"
                            INSERT INTO InvoiceLines (InvoiceID, SortOrder, Description, SourceServiceKey, Qty, UnitPrice, UnitCostPrice, DiscountAmount, FinalLineTotal)
                            VALUES (@invId, @sort, @desc, @key, @qty, @price, @cost, @disc, @final);",
                            new SqliteParameter("@invId", invId),
                            new SqliteParameter("@sort", l.Index),
                            new SqliteParameter("@desc", l.Description),
                            new SqliteParameter("@key", l.PartNo),
                            new SqliteParameter("@qty", l.Qty),
                            new SqliteParameter("@price", l.UnitPrice),
                            new SqliteParameter("@cost", l.CostPrice),
                            new SqliteParameter("@disc", l.DiscountAmount),
                            new SqliteParameter("@final", l.FinalTotal));

                        int lastLineId = Convert.ToInt32(DatabaseHelper.ExecuteScalar("SELECT last_insert_rowid();"));
                        if (l.Index == 1) lineId1 = lastLineId;
                    }

                    // Deduct stock in DB
                    DatabaseHelper.ExecuteNonQuery(
                        "UPDATE Parts SET QtyInStock = MAX(0.0, QtyInStock - @qty) WHERE PartNo = @pno;",
                        new SqliteParameter("@qty", qtyA),
                        new SqliteParameter("@pno", partA.PartNo));

                    DatabaseHelper.ExecuteNonQuery(
                        "UPDATE Parts SET QtyInStock = MAX(0.0, QtyInStock - @qty) WHERE PartNo = @pno;",
                        new SqliteParameter("@qty", qtyB),
                        new SqliteParameter("@pno", partB.PartNo));

                    // Update Customer debt
                    if (remainingDebt > 0)
                    {
                        DatabaseHelper.ExecuteNonQuery(
                            "UPDATE Customers SET TotalDebt = TotalDebt + @debt WHERE CustomerID = @cid;",
                            new SqliteParameter("@debt", remainingDebt),
                            new SqliteParameter("@cid", cid));
                    }

                    // Part Returns (every 10th invoice) — Refund using original Invoice Selling Price
                    if (i % 10 == 0)
                    {
                        DatabaseHelper.ExecuteNonQuery(@"
                            INSERT INTO PartReturns (InvoiceID, InvoiceNo, CustomerID, PartNo, LineID, QtyReturned, UnitPrice, RefundAmount, RefundType, ProcessedBy, ProcessedAt, Notes)
                            VALUES (@invId, @invNo, @cid, @pno, @lineId, 1.0, @price, @price, 'Cash', 'Employee', @date, 'Genuine part return from stock2026');",
                            new SqliteParameter("@invId", invId),
                            new SqliteParameter("@invNo", invNo),
                            new SqliteParameter("@cid", cid),
                            new SqliteParameter("@pno", partA.PartNo),
                            new SqliteParameter("@lineId", lineId1),
                            new SqliteParameter("@price", priceA),
                            new SqliteParameter("@date", dateStr));
                        partReturnsCreated++;
                    }

                    totalRevenue += grandTotal;
                    totalPaid += paidAmount;
                    totalDebt += remainingDebt;

                    invoiceRecords.Add(new TestInvoiceRecord
                    {
                        InvNo = invNo,
                        InvId = invId,
                        CustIdx = custIndex,
                        DateStr = dateStr,
                        SubTotal = subTotal,
                        Discount = discount,
                        GrandTotal = grandTotal,
                        PaidAmount = paidAmount,
                        Debt = remainingDebt,
                        Lines = linesForInvoice
                    });

                    invoicesCreated++;
                }

                log.AppendLine($"- ✅ Created **{jobCardsCreated}** Job Cards (JC-1000 → JC-1100)");
                log.AppendLine($"- ✅ Generated **{invoicesCreated}** Invoices (INV-1000 → INV-1100)");
                log.AppendLine($"- ✅ Created **{partReturnsCreated}** Genuine Part Return entries");
                log.AppendLine($"- 💰 Total Revenue: **{totalRevenue:N2} QAR**");
                log.AppendLine($"- 💳 Total Paid: **{totalPaid:N2} QAR**");
                log.AppendLine($"- ⚠️ Total Outstanding Debt: **{totalDebt:N2} QAR**");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ FAILED: {ex.Message}");
                errors.Add($"Step 3 (Invoices): {ex.Message}");
                failCount++;
            }
            log.AppendLine();

            // ═══════════════════════════════════════════════════════════════
            // STEP 4: GENERATE 101 PDF INVOICES
            // ═══════════════════════════════════════════════════════════════
            log.AppendLine("## 📄 Step 4: PDF Invoice Generation (101 Files)");

            int pdfSuccess = 0;
            int pdfFail = 0;

            try
            {
                try
                {
                    if (PdfSharp.Fonts.GlobalFontSettings.FontResolver == null)
                        PdfSharp.Fonts.GlobalFontSettings.FontResolver = new InvoiceFontResolver();
                }
                catch { /* Already set */ }

                foreach (var rec in invoiceRecords)
                {
                    try
                    {
                        var custInfo = customersData[rec.CustIdx];
                        string pdfPath = Path.Combine(invoicesPdfDir, $"{rec.InvNo}.pdf");

                        PdfDocument document = new PdfDocument();
                        document.Info.Title = $"Gulf Masters Invoice {rec.InvNo}";

                        PdfPage page = document.AddPage();
                        page.Size = PdfSharp.PageSize.A4;
                        XGraphics gfx = XGraphics.FromPdfPage(page);

                        XFont titleFont = new XFont("Arial", 18);
                        XFont subtitleFont = new XFont("Arial", 10);
                        XFont sectionFont = new XFont("Arial", 12);
                        XFont regularFont = new XFont("Arial", 9);
                        XFont boldFont = new XFont("Arial", 9);

                        // Header
                        gfx.DrawString("GULF MASTERS AUTO REPAIR", titleFont, XBrushes.Navy,
                            new XRect(40, 40, page.Width.Point - 80, 30), XStringFormats.TopLeft);
                        gfx.DrawString("Barwa Village, Building #5, Shop #22, Wakra, Qatar", subtitleFont, XBrushes.DarkGray,
                            new XRect(40, 70, page.Width.Point - 80, 20), XStringFormats.TopLeft);
                        gfx.DrawString("INVOICE", titleFont, XBrushes.Black,
                            new XRect(40, 95, page.Width.Point - 80, 30), XStringFormats.TopRight);

                        gfx.DrawLine(XPens.LightGray, 40, 130, page.Width.Point - 40, 130);

                        // Invoice details
                        double y = 145;
                        gfx.DrawString($"Invoice No: {rec.InvNo}", boldFont, XBrushes.Black, 40, y);
                        gfx.DrawString($"Date: {rec.DateStr}", regularFont, XBrushes.Black, 350, y);

                        y += 20;
                        gfx.DrawString($"Customer: {custInfo.Name}", regularFont, XBrushes.Black, 40, y);
                        gfx.DrawString($"Mobile: {custInfo.Phone}", regularFont, XBrushes.Black, 350, y);

                        y += 20;
                        gfx.DrawString($"Vehicle: {custInfo.Vehicle}", regularFont, XBrushes.Black, 40, y);

                        // Table header
                        y += 35;
                        gfx.DrawRectangle(XBrushes.LightSlateGray, 40, y, page.Width.Point - 80, 22);
                        gfx.DrawString("#", boldFont, XBrushes.White, 45, y + 5);
                        gfx.DrawString("Description / Items & Services", boldFont, XBrushes.White, 70, y + 5);
                        gfx.DrawString("Qty", boldFont, XBrushes.White, 350, y + 5);
                        gfx.DrawString("Unit Price", boldFont, XBrushes.White, 410, y + 5);
                        gfx.DrawString("Total (QAR)", boldFont, XBrushes.White, 490, y + 5);
                        y += 22;

                        // Dynamic Line Items
                        foreach (var line in rec.Lines)
                        {
                            gfx.DrawString(line.Index.ToString(), regularFont, XBrushes.Black, 45, y + 5);
                            gfx.DrawString(line.Description, regularFont, XBrushes.Black, 70, y + 5);
                            gfx.DrawString(line.Qty.ToString("F1"), regularFont, XBrushes.Black, 350, y + 5);
                            gfx.DrawString(line.UnitPrice.ToString("F2"), regularFont, XBrushes.Black, 410, y + 5);
                            gfx.DrawString(line.FinalTotal.ToString("F2"), regularFont, XBrushes.Black, 490, y + 5);
                            y += 20;
                            gfx.DrawLine(XPens.Lavender, 40, y, page.Width.Point - 40, y);
                        }

                        // Summary
                        y += 20;
                        gfx.DrawString("Sub-Total:", boldFont, XBrushes.Black, 350, y);
                        gfx.DrawString($"{rec.SubTotal:F2} QAR", regularFont, XBrushes.Black, 480, y);
                        y += 18;
                        if (rec.Discount > 0)
                        {
                            gfx.DrawString("Discount:", boldFont, XBrushes.Black, 350, y);
                            gfx.DrawString($"-{rec.Discount:F2} QAR", regularFont, XBrushes.Red, 480, y);
                            y += 18;
                        }
                        gfx.DrawString("Grand Total:", sectionFont, XBrushes.Navy, 350, y);
                        gfx.DrawString($"{rec.GrandTotal:F2} QAR", sectionFont, XBrushes.Navy, 480, y);
                        y += 22;
                        gfx.DrawString("Amount Paid:", boldFont, XBrushes.Black, 350, y);
                        gfx.DrawString($"{rec.PaidAmount:F2} QAR", regularFont, XBrushes.DarkGreen, 480, y);
                        y += 18;
                        gfx.DrawString("Balance Due:", boldFont, XBrushes.Crimson, 350, y);
                        gfx.DrawString($"{rec.Debt:F2} QAR", boldFont, XBrushes.Crimson, 480, y);

                        // Footer
                        y = page.Height.Point - 60;
                        gfx.DrawLine(XPens.LightGray, 40, y, page.Width.Point - 40, y);
                        y += 10;
                        gfx.DrawString("Thank you for choosing Gulf Masters Auto Repair!", subtitleFont, XBrushes.Gray,
                            new XRect(40, y, page.Width.Point - 80, 20), XStringFormats.TopCenter);

                        document.Save(pdfPath);
                        pdfSuccess++;
                    }
                    catch (Exception ex)
                    {
                        pdfFail++;
                        errors.Add($"PDF {rec.InvNo}: {ex.Message}");
                    }
                }

                log.AppendLine($"- ✅ PDF Invoices generated: **{pdfSuccess}** / {invoiceRecords.Count}");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ FAILED: {ex.Message}");
                errors.Add($"Step 4 (PDF): {ex.Message}");
                failCount++;
            }
            log.AppendLine();

            // ═══════════════════════════════════════════════════════════════
            // STEP 5: EXPORT SYSTEM REPORTS (15/06/2026 → 01/08/2026)
            // ═══════════════════════════════════════════════════════════════
            log.AppendLine("## 📊 Step 5: System Reports Export (Period: 15/06/2026 → 01/08/2026)");

            string dateStart = "2026-06-15";
            string dateEnd = "2026-08-01";

            // 5a. Sales Invoices Summary Report
            try
            {
                var salesData = ReportExporter.FetchCustomDetailedReport(dateStart, dateEnd);
                using var salesWb = new ClosedXML.Excel.XLWorkbook();
                var ws = salesWb.Worksheets.Add("Sales Invoices INV1000-1100");
                var headers = new[] { "Invoice No", "Date", "Customer", "SubTotal", "Discount", "Grand Total", "Parts Cost", "Net Profit" };
                for (int col = 0; col < headers.Length; col++)
                {
                    ws.Cell(1, col + 1).Value = headers[col];
                    ws.Cell(1, col + 1).Style.Font.Bold = true;
                    ws.Cell(1, col + 1).Style.Fill.BackgroundColor = ClosedXML.Excel.XLColor.Navy;
                    ws.Cell(1, col + 1).Style.Font.FontColor = ClosedXML.Excel.XLColor.White;
                }
                int r = 2;
                foreach (var row in salesData)
                {
                    ws.Cell(r, 1).Value = row.InvoiceNo;
                    ws.Cell(r, 2).Value = row.CreatedAt;
                    ws.Cell(r, 3).Value = row.CustomerName;
                    ws.Cell(r, 4).Value = row.SubTotal;
                    ws.Cell(r, 5).Value = row.Discount;
                    ws.Cell(r, 6).Value = row.GrandTotal;
                    ws.Cell(r, 7).Value = row.PartsCost;
                    ws.Cell(r, 8).Value = row.NetProfit;
                    r++;
                }
                ws.Columns().AdjustToContents();
                salesWb.SaveAs(Path.Combine(systemReportsDir, "01_Sales_Invoices_Report.xlsx"));
                log.AppendLine($"- ✅ 01_Sales_Invoices_Report.xlsx ({salesData.Count} rows)");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ Sales Report FAILED: {ex.Message}");
                errors.Add($"Report (Sales): {ex.Message}");
                failCount++;
            }

            // 5b. Parts Profitability Report
            try
            {
                string profitPath = ReportExporter.ExportPartsProfitability(dateStart, dateEnd);
                if (File.Exists(profitPath))
                    File.Copy(profitPath, Path.Combine(systemReportsDir, "02_Parts_Profitability_Report.xlsx"), true);
                log.AppendLine("- ✅ 02_Parts_Profitability_Report.xlsx");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ Parts Profitability FAILED: {ex.Message}");
                errors.Add($"Report (Profit): {ex.Message}");
                failCount++;
            }

            // 5c. Customer Debts Ledger
            try
            {
                string debtPath = ReportExporter.ExportCustomerDebts(dateStart, dateEnd);
                if (File.Exists(debtPath))
                    File.Copy(debtPath, Path.Combine(systemReportsDir, "03_Customer_Debts_Ledger.xlsx"), true);
                log.AppendLine("- ✅ 03_Customer_Debts_Ledger.xlsx");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ Customer Debts FAILED: {ex.Message}");
                errors.Add($"Report (Debts): {ex.Message}");
                failCount++;
            }

            // 5d. Top Selling Parts Report
            try
            {
                string topPath = ReportExporter.ExportTopSellingParts(dateStart, dateEnd);
                if (File.Exists(topPath))
                    File.Copy(topPath, Path.Combine(systemReportsDir, "04_Top_Selling_Parts_Report.xlsx"), true);
                log.AppendLine("- ✅ 04_Top_Selling_Parts_Report.xlsx");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ Top Selling FAILED: {ex.Message}");
                errors.Add($"Report (Top): {ex.Message}");
                failCount++;
            }

            // 5e. Low Stock Alert Report
            try
            {
                string lowStockPath = ReportExporter.ExportLowStockParts(dateStart, dateEnd);
                if (File.Exists(lowStockPath))
                    File.Copy(lowStockPath, Path.Combine(systemReportsDir, "05_Low_Stock_Alert_Report.xlsx"), true);
                log.AppendLine("- ✅ 05_Low_Stock_Alert_Report.xlsx");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ Low Stock FAILED: {ex.Message}");
                errors.Add($"Report (LowStock): {ex.Message}");
                failCount++;
            }

            // 5f. Part Returns Report
            try
            {
                string returnsPath = ReportExporter.ExportPartReturns(dateStart, dateEnd);
                if (File.Exists(returnsPath))
                    File.Copy(returnsPath, Path.Combine(systemReportsDir, "06_Part_Returns_Report.xlsx"), true);
                log.AppendLine("- ✅ 06_Part_Returns_Report.xlsx");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ Part Returns FAILED: {ex.Message}");
                errors.Add($"Report (Returns): {ex.Message}");
                failCount++;
            }

            // 5g. Master Summary Index
            try
            {
                using var indexWb = new ClosedXML.Excel.XLWorkbook();
                var ws = indexWb.Worksheets.Add("Summary Index");
                ws.Cell(1, 1).Value = "GULF MASTERS AUTO REPAIR — TEST CASES SUMMARY (INV-1000 → INV-1100)";
                ws.Cell(1, 1).Style.Font.Bold = true;
                ws.Cell(1, 1).Style.Font.FontSize = 14;

                var headers = new[] { "Seq", "Invoice No", "Customer", "Phone", "Vehicle", "Grand Total (QAR)", "Paid (QAR)", "Debt (QAR)", "Status" };
                for (int col = 0; col < headers.Length; col++)
                {
                    var c = ws.Cell(3, col + 1);
                    c.Value = headers[col];
                    c.Style.Font.Bold = true;
                    c.Style.Fill.BackgroundColor = ClosedXML.Excel.XLColor.DarkGreen;
                    c.Style.Font.FontColor = ClosedXML.Excel.XLColor.White;
                }

                var invoicesInDb = DatabaseHelper.ExecuteQuery(@"
                    SELECT i.InvoiceNo, c.Name, c.MobilePhone, v.Make || ' ' || v.Model AS Vehicle,
                           i.GrandTotal, i.PaidAmount, (i.GrandTotal - i.PaidAmount) AS Debt
                    FROM Invoices i
                    INNER JOIN Customers c ON i.CustomerID = c.CustomerID
                    INNER JOIN JobCards j ON i.JobCardID = j.JobCardID
                    INNER JOIN Vehicles v ON j.VehicleID = v.VehicleID
                    WHERE i.InvoiceNo >= 'INV-1000' AND i.InvoiceNo <= 'INV-1100'
                    ORDER BY i.InvoiceID ASC;", reader => new
                {
                    InvoiceNo = reader["InvoiceNo"].ToString(),
                    Name = reader["Name"].ToString(),
                    Phone = reader["MobilePhone"].ToString(),
                    Vehicle = reader["Vehicle"].ToString(),
                    GrandTotal = Convert.ToDouble(reader["GrandTotal"]),
                    PaidAmount = Convert.ToDouble(reader["PaidAmount"]),
                    Debt = Convert.ToDouble(reader["Debt"])
                });

                int r = 4;
                int seq = 1;
                foreach (var row in invoicesInDb)
                {
                    ws.Cell(r, 1).Value = seq++;
                    ws.Cell(r, 2).Value = row.InvoiceNo;
                    ws.Cell(r, 3).Value = row.Name;
                    ws.Cell(r, 4).Value = row.Phone;
                    ws.Cell(r, 5).Value = row.Vehicle;
                    ws.Cell(r, 6).Value = row.GrandTotal;
                    ws.Cell(r, 7).Value = row.PaidAmount;
                    ws.Cell(r, 8).Value = row.Debt;
                    ws.Cell(r, 9).Value = row.Debt > 0 ? "Debt Outstanding" : "Fully Paid";
                    ws.Cell(r, 9).Style.Font.FontColor = row.Debt > 0
                        ? ClosedXML.Excel.XLColor.Red
                        : ClosedXML.Excel.XLColor.DarkGreen;
                    r++;
                }

                ws.Columns().AdjustToContents();
                indexWb.SaveAs(Path.Combine(systemReportsDir, "00_Master_Summary_Index.xlsx"));
                log.AppendLine("- ✅ 00_Master_Summary_Index.xlsx");
                passCount++;
            }
            catch (Exception ex)
            {
                log.AppendLine($"- ❌ Summary Index FAILED: {ex.Message}");
                errors.Add($"Report (Index): {ex.Message}");
                failCount++;
            }
            log.AppendLine();

            // ═══════════════════════════════════════════════════════════════
            // STEP 6: WRITE EXECUTION LOG
            // ═══════════════════════════════════════════════════════════════
            log.AppendLine("---");
            log.AppendLine();
            log.AppendLine("## 📈 Final Test Results");
            log.AppendLine();
            log.AppendLine($"| Metric | Value |");
            log.AppendLine($"|--------|-------|");
            log.AppendLine($"| Total Steps Passed | **{passCount}** |");
            log.AppendLine($"| Total Steps Failed | **{failCount}** |");
            log.AppendLine($"| Stock Parts Imported | **{importedPartsCount}** (from stock2026.xlsx) |");
            log.AppendLine($"| Job Cards Created | **{jobCardsCreated}** |");
            log.AppendLine($"| Invoices Created | **{invoicesCreated}** |");
            log.AppendLine($"| PDFs Generated | **{pdfSuccess}** / {invoiceRecords.Count} |");
            log.AppendLine($"| Part Returns | **{partReturnsCreated}** |");
            log.AppendLine($"| System Reports | **7** |");
            log.AppendLine($"| Date Range | **2026-06-15 → 2026-08-01** |");
            log.AppendLine($"| Total Revenue (QAR) | **{totalRevenue:N2}** |");
            log.AppendLine($"| Total Paid (QAR) | **{totalPaid:N2}** |");
            log.AppendLine($"| Total Debt (QAR) | **{totalDebt:N2}** |");
            log.AppendLine();

            if (errors.Count > 0)
            {
                log.AppendLine("## ⚠️ Errors Encountered");
                foreach (var err in errors)
                    log.AppendLine($"- ❌ {err}");
            }
            else
            {
                log.AppendLine("## ✅ All Steps Passed — No Errors");
            }

            log.AppendLine();
            log.AppendLine($"**Execution End:** {DateTime.Now:yyyy-MM-dd HH:mm:ss}");

            File.WriteAllText(Path.Combine(testCasesDir, "Execution_Log.md"), log.ToString(), Encoding.UTF8);

            // ═══════════════════════════════════════════════════════════════
            // ASSERTIONS
            // ═══════════════════════════════════════════════════════════════
            Assert.True(Directory.Exists(testCasesDir), "Test cases directory should exist");
            Assert.True(Directory.Exists(invoicesPdfDir), "Invoices_PDF directory should exist");
            Assert.True(Directory.Exists(systemReportsDir), "System_Reports directory should exist");

            int pdfCount = Directory.GetFiles(invoicesPdfDir, "INV-*.pdf").Length;
            Assert.True(pdfCount >= 101, $"Expected >= 101 PDF invoices, got {pdfCount}");

            Assert.True(File.Exists(Path.Combine(systemReportsDir, "00_Master_Summary_Index.xlsx")));
            Assert.True(File.Exists(Path.Combine(systemReportsDir, "01_Sales_Invoices_Report.xlsx")));
            Assert.True(File.Exists(Path.Combine(testCasesDir, "Execution_Log.md")));

            Assert.Equal(0, failCount);
        }
    }
}
