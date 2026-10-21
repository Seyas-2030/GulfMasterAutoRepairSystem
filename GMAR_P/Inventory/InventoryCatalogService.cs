using GulfMasters.Database;
using Microsoft.Data.Sqlite;
using System;
using System.Collections.Generic;

namespace GulfMasters.Inventory
{
    /// <summary>
    /// Read-only inventory catalogue used by the UI after a workbook has been
    /// synchronized.  Keeping the UI on SQLite avoids reopening and reparsing
    /// the Excel file for every department selection.
    /// </summary>
    public static class InventoryCatalogService
    {
        public static List<string> GetDepartments() =>
            DatabaseHelper.ExecuteQuery(
                @"SELECT Category FROM InventoryCatalog
                   WHERE TRIM(COALESCE(Category, '')) <> ''
                   GROUP BY Category
                   ORDER BY MIN(DepartmentOrder), MIN(CatalogItemID);",
                reader => reader.GetString(0));

        public static List<PartsSyncEngine.StockPartEntry> GetPartsForCategory(string category)
        {
            if (string.IsNullOrWhiteSpace(category))
                return new List<PartsSyncEngine.StockPartEntry>();

            return DatabaseHelper.ExecuteQuery(
                @"SELECT PartNo, CarModel, QtyInStock, SalePrice, CostPrice, Location, BoxLabel
                  FROM InventoryCatalog
                  WHERE Category = @category COLLATE NOCASE
                  ORDER BY ItemOrder, CatalogItemID;",
                reader => new PartsSyncEngine.StockPartEntry
                {
                    PartNo = reader["PartNo"]?.ToString() ?? string.Empty,
                    Model = reader["CarModel"]?.ToString() ?? string.Empty,
                    BoxLabel = reader["BoxLabel"]?.ToString() ?? string.Empty,
                    Qty = Convert.ToDouble(reader["QtyInStock"]),
                    SalePrice = Convert.ToDouble(reader["SalePrice"]),
                    CostPrice = Convert.ToDouble(reader["CostPrice"]),
                    Location = reader["Location"]?.ToString() ?? string.Empty
                },
                new SqliteParameter("@category", category));
        }
    }
}
