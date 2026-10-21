using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using GulfMasters.Database;
using GulfMasters.ViewModels;
using Microsoft.Data.Sqlite;

namespace GulfMasters.Inventory
{
    /// <summary>
    /// Fast In-Memory RAM Cache for Inventory Catalog.
    /// Eliminates all disk/Excel reads when browsing departments and parts in UI.
    /// </summary>
    public static class StockMemoryCache
    {
        private static readonly object SyncLock = new();
        private static List<string> _departments = new();
        private static Dictionary<string, List<TechPartOption>> _categoryPartsMap = new(StringComparer.OrdinalIgnoreCase);
        public static bool IsLoaded { get; private set; }

        public static void Initialize()
        {
            lock (SyncLock)
            {
                // Auto-load saved stock file path if set
                string? savedPath = DatabaseInitializer.GetSetting("StockFilePath");
                if (!string.IsNullOrWhiteSpace(savedPath) && File.Exists(savedPath))
                {
                    GMAR_P.Inventory.StockSession.CurrentStockFile = savedPath;
                }

                ReloadFromDatabase();
            }
        }

        public static void ReloadFromDatabase()
        {
            lock (SyncLock)
            {
                _departments.Clear();
                _categoryPartsMap.Clear();

                // Fetch departments
                _departments = DatabaseHelper.ExecuteQuery(
                    @"SELECT Category FROM InventoryCatalog
                       WHERE TRIM(COALESCE(Category, '')) <> ''
                       GROUP BY Category
                       ORDER BY MIN(DepartmentOrder), MIN(CatalogItemID);",
                    reader => reader.GetString(0));

                // Fetch all parts into memory in a single query
                string query = @"
                    SELECT PartNo, Category, CarModel, QtyInStock, SalePrice, CostPrice, Location, BoxLabel
                    FROM InventoryCatalog
                    ORDER BY ItemOrder, CatalogItemID;";

                var allParts = DatabaseHelper.ExecuteQuery(query, reader =>
                {
                    string cat = reader["Category"]?.ToString() ?? string.Empty;
                    string partNo = reader["PartNo"]?.ToString() ?? string.Empty;
                    string model = reader["CarModel"]?.ToString() ?? string.Empty;
                    string box = reader["BoxLabel"]?.ToString() ?? string.Empty;
                    string loc = reader["Location"]?.ToString() ?? string.Empty;
                    double qty = Convert.ToDouble(reader["QtyInStock"]);
                    double sale = Convert.ToDouble(reader["SalePrice"]);
                    double cost = Convert.ToDouble(reader["CostPrice"]);

                    string boxPrefix = string.IsNullOrEmpty(box) ? "" : $"[{box}] ";
                    string priceStr = sale > 0 ? $" — {sale:F2} QAR" : "";
                    string modelStr = string.IsNullOrEmpty(model) ? "" : $" — {model}";
                    string locStr = string.IsNullOrEmpty(loc) ? "" : $" — Loc: {loc}";
                    string qtyStr = $" (Qty: {qty})";

                    var option = new TechPartOption
                    {
                        PartNo = partNo,
                        Model = model,
                        BoxLabel = box,
                        Location = loc,
                        Qty = qty,
                        SalePrice = sale,
                        CostPrice = cost,
                        DisplayLabel = $"{boxPrefix}{partNo}{modelStr}{locStr}{qtyStr}{priceStr}"
                    };

                    return (Category: cat, Option: option);
                });

                foreach (var item in allParts)
                {
                    if (string.IsNullOrEmpty(item.Category)) continue;
                    if (!_categoryPartsMap.TryGetValue(item.Category, out var list))
                    {
                        list = new List<TechPartOption>();
                        _categoryPartsMap[item.Category] = list;
                    }
                    list.Add(item.Option);
                }

                IsLoaded = true;
            }
        }

        public static List<string> GetDepartments()
        {
            lock (SyncLock)
            {
                if (!IsLoaded) ReloadFromDatabase();
                return new List<string>(_departments);
            }
        }

        public static List<TechPartOption> GetPartsForCategory(string category)
        {
            if (string.IsNullOrWhiteSpace(category)) return new List<TechPartOption>();

            lock (SyncLock)
            {
                if (!IsLoaded) ReloadFromDatabase();

                if (_categoryPartsMap.TryGetValue(category, out var list))
                {
                    return new List<TechPartOption>(list);
                }
                return new List<TechPartOption>();
            }
        }

        public static void DeductStockInMemory(string partNo, double qty)
        {
            if (string.IsNullOrWhiteSpace(partNo) || qty <= 0) return;

            lock (SyncLock)
            {
                foreach (var list in _categoryPartsMap.Values)
                {
                    foreach (var option in list)
                    {
                        if (string.Equals(option.PartNo, partNo, StringComparison.OrdinalIgnoreCase))
                        {
                            option.Qty = Math.Max(0.0, option.Qty - qty);
                            UpdateDisplayLabel(option);
                        }
                    }
                }
            }
        }

        public static void AddStockInMemory(string partNo, double qty)
        {
            if (string.IsNullOrWhiteSpace(partNo) || qty <= 0) return;

            lock (SyncLock)
            {
                foreach (var list in _categoryPartsMap.Values)
                {
                    foreach (var option in list)
                    {
                        if (string.Equals(option.PartNo, partNo, StringComparison.OrdinalIgnoreCase))
                        {
                            option.Qty += qty;
                            UpdateDisplayLabel(option);
                        }
                    }
                }
            }
        }

        private static void UpdateDisplayLabel(TechPartOption p)
        {
            string boxPrefix = string.IsNullOrEmpty(p.BoxLabel) ? "" : $"[{p.BoxLabel}] ";
            string priceStr = p.SalePrice > 0 ? $" — {p.SalePrice:F2} QAR" : "";
            string modelStr = string.IsNullOrEmpty(p.Model) ? "" : $" — {p.Model}";
            string locStr = string.IsNullOrEmpty(p.Location) ? "" : $" — Loc: {p.Location}";
            string qtyStr = $" (Qty: {p.Qty})";
            p.DisplayLabel = $"{boxPrefix}{p.PartNo}{modelStr}{locStr}{qtyStr}{priceStr}";
        }
    }
}
