using GMAR_P.Inventory;
using GulfMasters.Database;
using GulfMasters.Models;
using Microsoft.Data.Sqlite;
using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace GulfMasters.Inventory
{
    /// <summary>
    /// Handles all interactions with stock2026.xlsx (password-protected, opened via EPPlus).
    /// ClosedXML is reserved for admin report generation only.
    /// </summary>
    public class PartsSyncEngine
    {
        // EPPlus 8+ Modern License configuration
        static PartsSyncEngine()
        {
            ExcelPackage.License.SetNonCommercialPersonal("GulfMasters");
        }

        private const string ExcelPassword = "0000";

        public class ParsedPartInfo
        {
            public string PartNo { get; set; } = string.Empty;
            public string Description { get; set; } = string.Empty;
            public string Category { get; set; } = string.Empty;
            public string Prefix { get; set; } = string.Empty;
            public double QtyInExcel { get; set; }
            public double SealValue { get; set; }
            public double CalculatedQty => QtyInExcel;
            public string Location { get; set; } = string.Empty;
            public string CarModel { get; set; } = string.Empty;
            public double CostPrice { get; set; } = 0.0;
            public double SalePrice { get; set; } = 0.0;
            public bool IsNew { get; set; }
            public bool IsSelectedToImport { get; set; } = true;
            public int DepartmentOrder { get; set; }
            public int ItemOrder { get; set; }
            public string BoxLabel { get; set; } = string.Empty;
        }

        public class StockPartEntry
        {
            public string PartNo    { get; set; } = string.Empty;
            public string Model     { get; set; } = string.Empty;
            public string BoxLabel  { get; set; } = string.Empty;
            public double Qty       { get; set; }
            public double SalePrice { get; set; }
            public double CostPrice { get; set; }
            public string Location  { get; set; } = string.Empty;
        }

        // Sheet name -> (Category label, prefix)
        private static readonly Dictionary<string, (string Category, string Prefix)> WorksheetSchema
            = new(StringComparer.OrdinalIgnoreCase)
        {
            { "EVPARATER",        ("Evaporator",        "EV") },
            { "HEATER CORE",      ("Heater Core",       "HT") },
            { "DARIYER FILTER",   ("Dryer Filter",      "RD") },
            { "AC COMORESSURE",   ("Compressor",        "CO") },
            { "HOUSE",            ("Heater Housing",    "HA") },
            { "EXPANSHAN VALVEL", ("Expansion Valve",   "EX") },
            { "SWICH",            ("Pressure Switch",   "SW") },
            { "FILTER",           ("AC Filter",         "FI") },
            { "CONDANSOER",       ("Condenser",         "CN") },
            { "FAN",              ("Fan/Blower Motor",  "FA") }
        };

        // ----------------------------------------------------------------
        // Utility
        // ----------------------------------------------------------------
        public static string CleanQtyText(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "0";
            var cleaned = Regex.Replace(raw, @"[^0-9\-\.]", "");
            return string.IsNullOrEmpty(cleaned) ? "0" : cleaned;
        }

        private static bool IsStockHeaderOrCategory(string value)
        {
            string upper = value.Trim().ToUpperInvariant();
            return upper == "PART" || upper.StartsWith("PART NO") ||
                   upper.StartsWith("PARTS NO") || upper.StartsWith("PART NUMBER") ||
                   upper == "QTY" || upper == "QTV" || upper == "TOTAL" ||
                   upper == "HEATER" || upper == "EVAPORATOR" ||
                   upper == "FAN" || upper == "SWICH" || upper == "FILTER" ||
                   upper.Contains("AC COMP") || upper.Contains("CONDANSOER");
        }

        // ----------------------------------------------------------------
        // 1. Get sheet names from the password-protected Excel file
        // ----------------------------------------------------------------
        public static List<string> GetSheetNames(string filePath)
        {
            var names = new List<string>();
            using var pkg = OpenProtected(filePath);
            foreach (var ws in pkg.Workbook.Worksheets)
            {
                names.Add(ws.Name);
            }
            return names;
        }

        // ----------------------------------------------------------------
        // 2. Get all parts for a specific sheet/department (Dropdowns)
        // ----------------------------------------------------------------
        public static List<StockPartEntry> GetPartsForSheet(string filePath, string sheetName)
        {
            var results = new List<StockPartEntry>();
            using var pkg = OpenProtected(filePath);

            var ws = pkg.Workbook.Worksheets[sheetName];
            if (ws == null) return results;

            int rows = ws.Dimension?.Rows ?? 0;
            int cols = ws.Dimension?.Columns ?? 0;
            if (rows < 1 || cols < 1) return results;

            if (string.Equals(sheetName, "DARIYER FILTER", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(sheetName, "SWICH", StringComparison.OrdinalIgnoreCase))
            {
                return GetPartsForSheetVertical(ws, rows, cols);
            }

            int headerRow = -1;
            for (int r = 1; r <= Math.Min(6, rows) && headerRow < 0; r++)
                for (int c = 1; c <= cols; c++)
                {
                    string t = ws.Cells[r, c].Text.Trim().ToUpper();
                    if (t.Contains("BOX") || t.Contains("MASTER")) { headerRow = r; break; }
                }

            if (headerRow < 0)
                return GetPartsForSheetVertical(ws, rows, cols);

            var seenLabels  = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var dataGroups  = new List<(string Label, int StartCol)>();
            var priceGroups = new List<(string Label, int StartCol)>();

            for (int c = 1; c <= cols; c++)
            {
                string raw   = ws.Cells[headerRow, c].Text.Trim();
                string upper = raw.ToUpper();
                if (!upper.Contains("BOX") && !upper.Contains("MASTER")) continue;

                string norm = Regex.Replace(raw, @"\s*-\s*", "-").Trim();

                if (!seenLabels.Contains(norm))
                {
                    seenLabels.Add(norm);
                    dataGroups.Add((raw, c));
                }
                else
                {
                    priceGroups.Add((raw, c));
                }
            }

            static List<(string L, int S, int E)> WithEnds(List<(string Label, int StartCol)> g, int totalCols)
            {
                var r = new List<(string, int, int)>(g.Count);
                for (int i = 0; i < g.Count; i++)
                    r.Add((g[i].Label, g[i].StartCol, i + 1 < g.Count ? g[i + 1].StartCol - 1 : totalCols));
                return r;
            }

            var dataGroupsFull  = WithEnds(dataGroups,  cols);
            var priceGroupsFull = WithEnds(priceGroups, cols);

            int detailRow = headerRow + 1;
            for (int r = headerRow + 1; r <= Math.Min(headerRow + 4, rows); r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    string t = ws.Cells[r, c].Text.Trim().ToUpper();
                    if (t.Contains("PART") || t.Contains("PATR") || t == "QTY" || t.Contains("PRICE"))
                    { detailRow = r; goto foundDetail; }
                }
            }
            foundDetail:
            int dataStartRow = detailRow + 1;

            var priceMap = new Dictionary<(string, string), double>(comparer: new TupleIgnoreCaseComparer());

            foreach (var (label, startCol, endCol) in priceGroupsFull)
            {
                int pPartCol = -1, pCostCol = -1;
                for (int c = startCol; c <= endCol; c++)
                {
                    string t = ws.Cells[detailRow, c].Text.Trim().ToUpper();
                    if (pPartCol < 0 && (t.Contains("PART") || t.Contains("PATR"))) pPartCol = c;
                    else if (pCostCol < 0 && (t.Contains("COST") || t.Contains("PRICE"))) pCostCol = c;
                }
                if (pPartCol < 0) pPartCol = startCol;
                if (pCostCol < 0 && startCol + 1 <= endCol) pCostCol = startCol + 1;

                string normLabel = Regex.Replace(label, @"\s*-\s*", "-").Trim();

                for (int r = dataStartRow; r <= rows; r++)
                {
                    string pno = ws.Cells[r, pPartCol].Text.Trim();
                    if (string.IsNullOrEmpty(pno)) continue;
                    if (pCostCol > 0 && double.TryParse(ws.Cells[r, pCostCol].Text.Trim(), out double pc) && pc > 0)
                        priceMap[(normLabel, NormalizePart(pno))] = pc;
                }
            }

            foreach (var (label, startCol, endCol) in dataGroupsFull)
            {
                int partNoIdx = -1, qtyIdx = -1, salePriceIdx = -1, costPriceIdx = -1;

                for (int c = startCol; c <= endCol; c++)
                {
                    string t = ws.Cells[detailRow, c].Text.Trim().ToUpper();
                    if (string.IsNullOrEmpty(t)) continue;

                    if (partNoIdx < 0 && (t.Contains("PART") || t.Contains("PATR")))
                        partNoIdx = c;
                    else if (qtyIdx < 0 && (t == "QTY" || t == "QTV" || t.Contains("QTY")))
                        qtyIdx = c;
                    else if (salePriceIdx < 0 && (t == "SALE" || t == "SAL" || t.Contains("SALE PRICE") || t.Contains("SELL") || t.Contains("RETAIL")))
                        salePriceIdx = c;
                    else if (costPriceIdx < 0 && t.Contains("COST"))
                        costPriceIdx = c;
                }

                if (partNoIdx < 0) partNoIdx = startCol;
                if (qtyIdx < 0 && startCol + 1 <= endCol) qtyIdx = startCol + 1;

                string normLabel = Regex.Replace(label, @"\s*-\s*", "-").Trim();

                for (int r = dataStartRow; r <= rows; r++)
                {
                    string partNo = ws.Cells[r, partNoIdx].Text.Trim();
                    if (string.IsNullOrEmpty(partNo)) continue;
                    string upperPN = partNo.ToUpper();
                    if (IsStockHeaderOrCategory(upperPN)) continue;

                    double qty = 0, sale = 0, cost = 0;
                    if (qtyIdx > 0)       double.TryParse(CleanQtyText(ws.Cells[r, qtyIdx].Text), out qty);
                    if (salePriceIdx > 0) double.TryParse(ws.Cells[r, salePriceIdx].Text.Trim(), out sale);
                    if (costPriceIdx > 0) double.TryParse(ws.Cells[r, costPriceIdx].Text.Trim(), out cost);

                    if (cost <= 0 && priceMap.TryGetValue((normLabel, NormalizePart(partNo)), out double mapped))
                        cost = mapped;
                    if (sale <= 0 && cost > 0) sale = cost;

                    results.Add(new StockPartEntry
                    {
                        PartNo    = partNo,
                        BoxLabel  = label,
                        Qty       = qty,
                        SalePrice = sale,
                        CostPrice = cost
                    });
                }
            }

            return results;
        }

        private static string NormalizePart(string p) =>
            Regex.Replace(p.Trim().ToUpper(), @"\s+", " ");

        private class TupleIgnoreCaseComparer : IEqualityComparer<(string, string)>
        {
            public bool Equals((string, string) x, (string, string) y) =>
                string.Equals(x.Item1, y.Item1, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(x.Item2, y.Item2, StringComparison.OrdinalIgnoreCase);

            public int GetHashCode((string, string) obj) =>
                HashCode.Combine(
                    obj.Item1?.ToUpperInvariant()?.GetHashCode() ?? 0,
                    obj.Item2?.ToUpperInvariant()?.GetHashCode() ?? 0);
        }

        private static List<StockPartEntry> GetPartsForSheetVertical(ExcelWorksheet ws, int rows, int cols)
        {
            var results = new List<StockPartEntry>();

            int startRow     = 2;
            int partNoIdx    = 1;
            int qtyIdx       = 2;
            int salePriceIdx = -1;
            int costPriceIdx = -1;
            int sealAdjIdx   = -1;
            int modelIdx     = -1;

            bool foundHeader = false;
            for (int r = 1; r <= Math.Min(3, rows) && !foundHeader; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    string raw = ws.Cells[r, c].Text.Trim();
                    string t   = raw.ToUpper();
                    if (string.IsNullOrEmpty(t)) continue;

                    bool isPartHeader =
                        t == "PARTS NO" || t == "PARTS" || t == "PART NO" ||
                        t.Contains("PATR") ||
                        t == "EVAPORATOR" || t.StartsWith("EVAPORATOR") ||
                        t == "HEATER"     || t.StartsWith("HEATER") ||
                        t == "FAN"        ||
                        t == "CONDANSOER" || t.StartsWith("CONDANSOER") ||
                        t == "SWICH"      ||
                        t == "FILTER"     ||
                        t.Contains("AC COMPRESSUER") || t.Contains("AC COMP");

                    if (partNoIdx == 1 && isPartHeader)
                    {
                        partNoIdx = c;
                        startRow  = r + 1;
                        foundHeader = true;
                    }

                    if (qtyIdx == 2 && (t == "QTY" || t == "QTV" || t.Contains("QTY")))
                        qtyIdx = c;

                    if (salePriceIdx < 0 &&
                        (t == "SALE" || t == "SAL" ||
                         t.Contains("SALE PRICE") || t.Contains("SELL") || t.Contains("RETAIL")))
                        salePriceIdx = c;

                    if (sealAdjIdx < 0 && t.Contains("SEAL") && !t.Contains("SALE"))
                        sealAdjIdx = c;

                    if (costPriceIdx < 0 && t.Contains("COST"))
                        costPriceIdx = c;

                    if (modelIdx < 0 && (t.Contains("MODEL") || t.Contains("BRAND")))
                        modelIdx = c;
                }
            }

            for (int r = startRow; r <= rows; r++)
            {
                string partNo = ws.Cells[r, partNoIdx].Text.Trim();
                if (string.IsNullOrEmpty(partNo)) continue;

                string upperPN = partNo.ToUpper();
                if (IsStockHeaderOrCategory(upperPN))
                    continue;

                double qty = 0, sale = 0, cost = 0;
                if (double.TryParse(CleanQtyText(ws.Cells[r, qtyIdx].Text), out double rawQty))
                    qty = rawQty;

                if (salePriceIdx > 0)
                {
                    double.TryParse(ws.Cells[r, salePriceIdx].Text.Trim(), out sale);
                    if (sale < 0) sale = 0;
                }

                if (costPriceIdx > 0)
                    double.TryParse(ws.Cells[r, costPriceIdx].Text.Trim(), out cost);

                if (sale <= 0 && cost > 0) sale = cost;

                string model = modelIdx > 0 ? ws.Cells[r, modelIdx].Text.Trim() : string.Empty;

                results.Add(new StockPartEntry
                {
                    PartNo    = partNo,
                    BoxLabel  = string.Empty,
                    Model     = model,
                    Qty       = qty,
                    SalePrice = sale,
                    CostPrice = cost
                });
            }

            return results;
        }

        public static string GetCellStr(ExcelWorksheet ws, int row, int col)
        {
            if (row < 1 || col < 1) return string.Empty;
            var val = ws.Cells[row, col].Value;
            if (val == null) return string.Empty;
            return val.ToString()?.Trim() ?? string.Empty;
        }

        // ----------------------------------------------------------------
        // 3. Full parse for Inventory Sync Window
        // ----------------------------------------------------------------
        public static (List<ParsedPartInfo> ExistingParts, List<ParsedPartInfo> NewParts) ParseExcelFile(string filePath) =>
            ParseExcelFile(filePath, out _);

        public static (List<ParsedPartInfo> ExistingParts, List<ParsedPartInfo> NewParts) ParseExcelFile(
            string filePath, out List<ParsedPartInfo> catalogItems)
        {
            var existingParts = new List<ParsedPartInfo>();
            var newParts = new List<ParsedPartInfo>();
            catalogItems = new List<ParsedPartInfo>();

            var existingPartNos = DatabaseHelper
                .ExecuteQuery("SELECT PartNo FROM Parts;", reader => reader["PartNo"].ToString()!)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);

            var parsedPartsDict = new Dictionary<string, ParsedPartInfo>(StringComparer.OrdinalIgnoreCase);

            using var pkg = OpenProtected(filePath);

            int departmentOrder = 0;
            foreach (var ws in pkg.Workbook.Worksheets)
            {
                departmentOrder++;
                string sheetName = ws.Name.Trim();
                
                string category = sheetName;
                string prefix = WorksheetSchema.TryGetValue(sheetName, out var mapping)
                    ? mapping.Prefix
                    : (sheetName.Length >= 2 ? sheetName.Substring(0, 2).ToUpper() : sheetName.ToUpper());

                int rows = ws.Dimension?.Rows ?? 0;
                int cols = ws.Dimension?.Columns ?? 0;
                if (rows < 1 || cols < 1) continue;

                int headerRow = -1;
                for (int r = 1; r <= Math.Min(6, rows) && headerRow < 0; r++)
                    for (int c = 1; c <= cols; c++)
                    {
                        string t = GetCellStr(ws, r, c).ToUpper();
                        if (t.Contains("BOX") || t.Contains("MASTER")) { headerRow = r; break; }
                    }

                if (headerRow >= 1 && !string.Equals(sheetName, "DARIYER FILTER", StringComparison.OrdinalIgnoreCase) && !string.Equals(sheetName, "SWICH", StringComparison.OrdinalIgnoreCase))
                {
                    var seenLabels  = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    var dataGroups  = new List<(string Label, int StartCol)>();
                    var priceGroups = new List<(string Label, int StartCol)>();

                    for (int c = 1; c <= cols; c++)
                    {
                        string raw   = GetCellStr(ws, headerRow, c);
                        string upper = raw.ToUpper();
                        if (!upper.Contains("BOX") && !upper.Contains("MASTER")) continue;

                        string norm = Regex.Replace(raw, @"\s*-\s*", "-").Trim();

                        if (!seenLabels.Contains(norm))
                        {
                            seenLabels.Add(norm);
                            dataGroups.Add((raw, c));
                        }
                        else
                        {
                            priceGroups.Add((raw, c));
                        }
                    }

                    static List<(string L, int S, int E)> WithEnds(List<(string Label, int StartCol)> g, int totalCols)
                    {
                        var res = new List<(string, int, int)>(g.Count);
                        for (int i = 0; i < g.Count; i++)
                            res.Add((g[i].Label, g[i].StartCol, i + 1 < g.Count ? g[i + 1].StartCol - 1 : totalCols));
                        return res;
                    }

                    var dataGroupsFull  = WithEnds(dataGroups, cols);
                    var priceGroupsFull = WithEnds(priceGroups, cols);

                    int detailRow = headerRow + 1;
                    for (int r = headerRow + 1; r <= Math.Min(headerRow + 4, rows); r++)
                    {
                        for (int c = 1; c <= cols; c++)
                        {
                            string t = GetCellStr(ws, r, c).ToUpper();
                            if (t.Contains("PART") || t.Contains("PATR") || t == "QTY" || t.Contains("PRICE"))
                            { detailRow = r; goto foundMultiDetail; }
                        }
                    }
                    foundMultiDetail:
                    int dataStartRow = detailRow + 1;

                    var priceMap = new Dictionary<(string, string), double>(comparer: new TupleIgnoreCaseComparer());
                    foreach (var (label, startCol, endCol) in priceGroupsFull)
                    {
                        int pPartCol = -1, pCostCol = -1;
                        for (int c = startCol; c <= endCol; c++)
                        {
                            string t = GetCellStr(ws, detailRow, c).ToUpper();
                            if (pPartCol < 0 && (t.Contains("PART") || t.Contains("PATR"))) pPartCol = c;
                            else if (pCostCol < 0 && (t.Contains("COST") || t.Contains("PRICE"))) pCostCol = c;
                        }
                        if (pPartCol < 0) pPartCol = startCol;
                        if (pCostCol < 0 && startCol + 1 <= endCol) pCostCol = startCol + 1;

                        string normLabel = Regex.Replace(label, @"\s*-\s*", "-").Trim();

                        for (int r = dataStartRow; r <= rows; r++)
                        {
                            string pno = GetCellStr(ws, r, pPartCol);
                            if (string.IsNullOrEmpty(pno)) continue;
                            if (pCostCol > 0 && double.TryParse(GetCellStr(ws, r, pCostCol), out double pc) && pc > 0)
                                priceMap[(normLabel, NormalizePart(pno))] = pc;
                        }
                    }

                    int groupIndex = 0;
                    foreach (var (label, startCol, endCol) in dataGroupsFull)
                    {
                        groupIndex++;
                        int partNoIdx = -1, qtyIdx = -1, salePriceIdx = -1, costPriceIdx = -1, locIdx = -1, modIdx = -1;

                        for (int c = startCol; c <= endCol; c++)
                        {
                            string t = GetCellStr(ws, detailRow, c).ToUpper();
                            if (string.IsNullOrEmpty(t)) continue;

                            if (partNoIdx < 0 && (t.Contains("PART") || t.Contains("PATR")))
                                partNoIdx = c;
                            else if (qtyIdx < 0 && (t == "QTY" || t == "QTV" || t.Contains("QTY")))
                                qtyIdx = c;
                            else if (salePriceIdx < 0 && (t == "SALE" || t == "SAL" || t.Contains("SALE PRICE") || t.Contains("SELL") || t.Contains("RETAIL")))
                                salePriceIdx = c;
                            else if (costPriceIdx < 0 && t.Contains("COST"))
                                costPriceIdx = c;
                            else if (locIdx < 0 && (t.Contains("LOCATION") || t.Contains("PLAS")))
                                locIdx = c;
                            else if (modIdx < 0 && (t.Contains("MODEL") || t.Contains("BRAND")))
                                modIdx = c;
                        }

                        if (partNoIdx < 0) partNoIdx = startCol;
                        if (qtyIdx < 0 && startCol + 1 <= endCol) qtyIdx = startCol + 1;

                        string normLabel = Regex.Replace(label, @"\s*-\s*", "-").Trim();

                        for (int r = dataStartRow; r <= rows; r++)
                        {
                            string partNo = GetCellStr(ws, r, partNoIdx);
                            if (string.IsNullOrEmpty(partNo) || IsStockHeaderOrCategory(partNo.ToUpper()))
                                continue;

                            double qty = 0, sale = 0, cost = 0;
                            if (qtyIdx > 0) double.TryParse(CleanQtyText(GetCellStr(ws, r, qtyIdx)), out qty);
                            if (salePriceIdx > 0) double.TryParse(GetCellStr(ws, r, salePriceIdx), out sale);
                            if (costPriceIdx > 0) double.TryParse(GetCellStr(ws, r, costPriceIdx), out cost);

                            if (cost <= 0 && priceMap.TryGetValue((normLabel, NormalizePart(partNo)), out double mapped))
                                cost = mapped;
                            if (sale <= 0 && cost > 0) sale = cost;

                            string loc = locIdx > 0 ? GetCellStr(ws, r, locIdx) : string.Empty;
                            string mod = modIdx > 0 ? GetCellStr(ws, r, modIdx) : string.Empty;

                            catalogItems.Add(new ParsedPartInfo
                            {
                                PartNo = partNo,
                                Description = $"{category} — {partNo}",
                                Category = category,
                                Prefix = prefix,
                                QtyInExcel = qty,
                                Location = loc,
                                CarModel = mod,
                                CostPrice = cost,
                                SalePrice = sale,
                                DepartmentOrder = departmentOrder,
                                ItemOrder = (r * 100) + groupIndex,
                                BoxLabel = label
                            });

                            if (parsedPartsDict.TryGetValue(partNo, out var existingParsed))
                            {
                                existingParsed.QtyInExcel += qty;
                                if (!string.IsNullOrEmpty(loc)) existingParsed.Location = loc;
                                if (!string.IsNullOrEmpty(mod)) existingParsed.CarModel = mod;
                                if (cost > 0) existingParsed.CostPrice = cost;
                                if (sale > 0) existingParsed.SalePrice = sale;
                            }
                            else
                            {
                                var info = new ParsedPartInfo
                                {
                                    PartNo = partNo,
                                    Description = $"{category} — {partNo}",
                                    Category = category,
                                    Prefix = prefix,
                                    QtyInExcel = qty,
                                    Location = loc,
                                    CarModel = mod,
                                    CostPrice = cost,
                                    SalePrice = sale,
                                    DepartmentOrder = departmentOrder,
                                    ItemOrder = (r * 100) + groupIndex,
                                    IsNew = !existingPartNos.Contains(partNo)
                                };
                                parsedPartsDict[partNo] = info;
                            }
                        }
                    }
                }
                else
                {
                    int startRow = 1;
                    int partNoIdx = -1;
                    var qtyIndices = new List<int>();
                    int sealIdx = -1;
                    int locationIdx = -1;
                    int modelIdx = -1;
                    int costPriceIdx = -1;
                    int salePriceIdx = -1;

                    for (int r = 1; r <= Math.Min(15, rows); r++)
                    {
                        for (int c = 1; c <= cols; c++)
                        {
                            string txt = GetCellStr(ws, r, c).ToUpper();
                            if (string.IsNullOrEmpty(txt)) continue;

                            if (partNoIdx == -1 && (txt.Contains("PART") || txt.Contains("PATR") || txt.Contains("EVAPORATOR") || txt.Contains("HEATER") || txt.Contains("FAN") || txt.Contains("AC COMP") || txt.Contains("CONDANSOER") || txt.Contains("SWICH") || txt.Contains("FILTER")))
                            {
                                partNoIdx = c;
                                startRow = r + 1;
                            }
                            if ((txt == "QTY" || txt == "QTV" || txt.Contains("QTY") || txt.Contains("QUANTITY") || txt.Contains("STOCK") || txt.Contains("BALANCE")) && !qtyIndices.Contains(c))
                            {
                                qtyIndices.Add(c);
                            }
                            if (sealIdx == -1 && txt.Contains("SEAL") && !txt.Contains("SALE"))
                            {
                                sealIdx = c;
                            }
                            if (locationIdx == -1 && (txt.Contains("LOCATION") || txt.Contains("PLAS")))
                            {
                                locationIdx = c;
                            }
                            if (modelIdx == -1 && (txt.Contains("MODEL") || txt.Contains("BRAND")))
                            {
                                modelIdx = c;
                            }
                            if (costPriceIdx == -1 && txt.Contains("COST"))
                            {
                                costPriceIdx = c;
                            }
                            if (salePriceIdx == -1 && (txt == "SALE" || txt == "SAL" || txt.Contains("SALE PRICE") || txt.Contains("SELL") || txt.Contains("RETAIL")))
                            {
                                salePriceIdx = c;
                            }
                        }
                        if (partNoIdx != -1 && qtyIndices.Count > 0) break;
                    }

                    if (partNoIdx <= 0) partNoIdx = 1;
                    if (qtyIndices.Count == 0) qtyIndices.Add(2);

                    for (int r = startRow; r <= rows; r++)
                    {
                        string partNo = GetCellStr(ws, r, partNoIdx);
                        if (string.IsNullOrEmpty(partNo) || IsStockHeaderOrCategory(partNo.ToUpper()))
                            continue;

                        double qty = 0, seal = 0, cost = 0, sale = 0;
                        foreach (int qtyIdx in qtyIndices)
                        {
                            if (double.TryParse(CleanQtyText(GetCellStr(ws, r, qtyIdx)), out double columnQty))
                                qty += columnQty;
                        }
                        if (sealIdx > 0) double.TryParse(CleanQtyText(GetCellStr(ws, r, sealIdx)), out seal);
                        if (costPriceIdx > 0) double.TryParse(CleanQtyText(GetCellStr(ws, r, costPriceIdx)), out cost);
                        if (salePriceIdx > 0) double.TryParse(CleanQtyText(GetCellStr(ws, r, salePriceIdx)), out sale);

                        if (sale <= 0 && cost > 0) sale = cost;

                        string location = locationIdx > 0 ? GetCellStr(ws, r, locationIdx) : string.Empty;
                        string model = modelIdx > 0 ? GetCellStr(ws, r, modelIdx) : string.Empty;

                        for (int quantityOrder = 0; quantityOrder < qtyIndices.Count; quantityOrder++)
                        {
                            int qtyColumn = qtyIndices[quantityOrder];
                            double itemQty = 0;
                            double.TryParse(CleanQtyText(GetCellStr(ws, r, qtyColumn)), out itemQty);
                            string boxLabel = ResolveBoxLabel(ws, startRow - 1, qtyColumn);
                            catalogItems.Add(new ParsedPartInfo
                            {
                                PartNo = partNo,
                                Description = $"{category} — {partNo}",
                                Category = category,
                                Prefix = prefix,
                                QtyInExcel = itemQty,
                                Location = location,
                                CarModel = model,
                                CostPrice = cost,
                                SalePrice = sale,
                                DepartmentOrder = departmentOrder,
                                ItemOrder = (r * 100) + quantityOrder,
                                BoxLabel = boxLabel
                            });
                        }

                        if (parsedPartsDict.TryGetValue(partNo, out var existingParsed))
                        {
                            existingParsed.QtyInExcel += qty;
                            existingParsed.SealValue += seal;
                            if (!string.IsNullOrEmpty(location)) existingParsed.Location = location;
                            if (!string.IsNullOrEmpty(model)) existingParsed.CarModel = model;
                            if (cost > 0) existingParsed.CostPrice = cost;
                            if (sale > 0) existingParsed.SalePrice = sale;
                        }
                        else
                        {
                            var info = new ParsedPartInfo
                            {
                                PartNo = partNo,
                                Description = $"{category} — {partNo}",
                                Category = category,
                                Prefix = prefix,
                                QtyInExcel = qty,
                                SealValue = seal,
                                Location = location,
                                CarModel = model,
                                CostPrice = cost,
                                SalePrice = sale,
                                DepartmentOrder = departmentOrder,
                                ItemOrder = r * 100,
                                IsNew = !existingPartNos.Contains(partNo)
                            };
                            parsedPartsDict[partNo] = info;
                        }
                    }
                }
            }

            foreach (var part in parsedPartsDict.Values)
            {
                if (part.IsNew)
                    newParts.Add(part);
                else
                    existingParts.Add(part);
            }

            return (existingParts, newParts);
        }

        private static string ResolveBoxLabel(ExcelWorksheet worksheet, int headerRow, int quantityColumn)
        {
            for (int row = Math.Max(1, headerRow); row >= 1; row--)
            {
                string label = worksheet.Cells[row, quantityColumn].Text.Trim();
                if (label.Contains("BOX", StringComparison.OrdinalIgnoreCase) ||
                    label.Contains("MASTER", StringComparison.OrdinalIgnoreCase))
                    return label;
            }
            return string.Empty;
        }

        public static InventorySyncResult SynchronizeFromFile(string filePath, bool isBackgroundSync = false)
        {
            Exception? lastError = null;
            for (int attempt = 1; attempt <= 5; attempt++)
            {
                try
                {
                    var (existingParts, newParts) = ParseExcelFile(filePath, out var catalogItems);

                    CommitSyncToDatabase(existingParts, newParts);

                    CommitCatalogToDatabase(catalogItems);

                    // Reload RAM memory cache instantly
                    StockMemoryCache.ReloadFromDatabase();

                    DatabaseInitializer.SetSetting("StockFilePath", filePath);

                    string description = $"Live Excel synchronization ({(isBackgroundSync ? "watcher" : "manual")}): updated {existingParts.Count}, imported {newParts.Count}";
                    DatabaseHelper.ExecuteNonQuery(@"
                        INSERT INTO AuditTrail (ActionType, EntityType, Description, OldValue, NewValue, UserName, Timestamp)
                        VALUES ('INVENTORY_SYNC', 'Inventory', @desc, @oldVal, @newVal, 'system', @time);",
                        new Microsoft.Data.Sqlite.SqliteParameter("@desc", description),
                        new Microsoft.Data.Sqlite.SqliteParameter("@oldVal", $"Existing: {existingParts.Count}"),
                        new Microsoft.Data.Sqlite.SqliteParameter("@newVal", $"Imported: {newParts.Count}"),
                        new Microsoft.Data.Sqlite.SqliteParameter("@time", DateTime.UtcNow.ToString("o")));

                    return new InventorySyncResult(existingParts.Count, newParts.Count);
                }
                catch (IOException ex) { lastError = ex; System.Threading.Thread.Sleep(attempt * 250); }
                catch (UnauthorizedAccessException ex) { lastError = ex; System.Threading.Thread.Sleep(attempt * 250); }
            }
            throw new IOException("The inventory file is temporarily unavailable after several retries.", lastError);
        }

        public static void LogSyncError(string filePath, Exception error)
        {
            try
            {
                DatabaseHelper.ExecuteNonQuery(@"
                    INSERT INTO AuditTrail (ActionType, EntityType, Description, UserName, Timestamp)
                    VALUES ('INVENTORY_SYNC_ERROR', 'Inventory', @desc, 'system', @time);",
                    new Microsoft.Data.Sqlite.SqliteParameter("@desc", $"{filePath}: {error.Message}"),
                    new Microsoft.Data.Sqlite.SqliteParameter("@time", DateTime.UtcNow.ToString("o")));
            }
            catch { }
        }

        public static void WriteBackStockDeductions(string filePath, Dictionary<string, double> partDeductions)
        {
            if (partDeductions == null || partDeductions.Count == 0) return;

            MemoryStream inputStream;
            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                inputStream = new MemoryStream((int)fs.Length);
                fs.CopyTo(inputStream);
                inputStream.Position = 0;
            }

            var remainingDeductions = partDeductions
                .Where(d => !string.IsNullOrWhiteSpace(d.Key) && d.Value > 0)
                .GroupBy(d => d.Key.Trim(), StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.Sum(d => d.Value), StringComparer.OrdinalIgnoreCase);

            ExcelPackage? pkg = null;
            bool isEncrypted = false;
            try
            {
                pkg = new ExcelPackage(inputStream);
                _ = pkg.Workbook.Worksheets.Count;
            }
            catch
            {
                pkg?.Dispose();
                inputStream.Position = 0;
                pkg = new ExcelPackage(inputStream, ExcelPassword);
                isEncrypted = true;
            }

            try
            {
                foreach (var ws in pkg.Workbook.Worksheets)
                {
                    int rows = ws.Dimension?.Rows ?? 0;
                    int cols = ws.Dimension?.Columns ?? 0;
                    if (rows < 1) continue;

                    int startRow  = 1;
                    int partNoCol = -1;
                    var qtyCols   = new List<int>();

                    for (int r = 1; r <= Math.Min(6, rows); r++)
                    {
                        bool rowHasPartHeader = false;
                        for (int c = 1; c <= cols; c++)
                        {
                            string txt = ws.Cells[r, c].Text.Trim().ToUpper();
                            if (string.IsNullOrEmpty(txt)) continue;

                            if (partNoCol < 0 &&
                                (txt.Contains("PART") || txt.Contains("PATR") ||
                                 txt == "EVAPORATOR"  || txt.StartsWith("EVAPORATOR") ||
                                 txt == "HEATER"      || txt.StartsWith("HEATER") ||
                                 txt == "FAN"         || txt == "SWICH" || txt == "FILTER" ||
                                 txt.Contains("CONDANSOER") || txt.Contains("AC COMP")))
                            {
                                partNoCol        = c;
                                startRow         = r + 1;
                                rowHasPartHeader = true;
                            }

                            if (txt == "QTY" || txt == "QTV" || txt.Contains("QTY"))
                                if (!qtyCols.Contains(c)) qtyCols.Add(c);
                        }

                        if (rowHasPartHeader) break;
                    }

                    if (partNoCol <= 0) partNoCol = 1;
                    if (qtyCols.Count == 0)
                    {
                        if (cols >= 2) qtyCols.Add(2);
                        else continue;
                    }

                    for (int r = startRow; r <= rows; r++)
                    {
                        string partNo = ws.Cells[r, partNoCol].Text.Trim();
                        if (string.IsNullOrEmpty(partNo)) continue;

                        string upperPN = partNo.ToUpper();
                        if (IsStockHeaderOrCategory(upperPN))
                            continue;

                        if (!remainingDeductions.TryGetValue(partNo, out double remainingQty) || remainingQty <= 0)
                            continue;

                        foreach (int qtyCol in qtyCols)
                        {
                            string rawCell = ws.Cells[r, qtyCol].Text.Trim();
                            if (string.IsNullOrEmpty(rawCell)) continue;

                            if (double.TryParse(CleanQtyText(rawCell), out double currentQty) && currentQty > 0)
                            {
                                double deductedQty = Math.Min(currentQty, remainingQty);
                                double newQty = currentQty - deductedQty;
                                ws.Cells[r, qtyCol].Value = newQty;
                                remainingDeductions[partNo] -= deductedQty;
                                break;
                            }
                        }
                    }
                }

                using var outputStream = new MemoryStream();
                if (isEncrypted)
                    pkg.SaveAs(outputStream, ExcelPassword);
                else
                    pkg.SaveAs(outputStream);

                outputStream.Position = 0;

                WriteWorkbookBytesWithRetry(filePath, outputStream.ToArray());
            }
            finally
            {
                pkg?.Dispose();
                inputStream.Dispose();
            }
        }

        public static void WriteBackStockReturns(string filePath, Dictionary<string, double> partReturns)
        {
            if (partReturns == null || partReturns.Count == 0) return;

            MemoryStream inputStream;
            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                inputStream = new MemoryStream((int)fs.Length);
                fs.CopyTo(inputStream);
                inputStream.Position = 0;
            }

            var returnMap = new Dictionary<string, double>(partReturns, StringComparer.OrdinalIgnoreCase);

            ExcelPackage? pkg = null;
            bool isEncrypted = false;
            try
            {
                pkg = new ExcelPackage(inputStream);
                _ = pkg.Workbook.Worksheets.Count;
            }
            catch
            {
                pkg?.Dispose();
                inputStream.Position = 0;
                pkg = new ExcelPackage(inputStream, ExcelPassword);
                isEncrypted = true;
            }

            try
            {
                foreach (var ws in pkg.Workbook.Worksheets)
                {
                    int rows = ws.Dimension?.Rows ?? 0;
                    int cols = ws.Dimension?.Columns ?? 0;
                    if (rows < 1) continue;

                    int startRow  = 1;
                    int partNoCol = -1;
                    var qtyCols   = new List<int>();

                    for (int r = 1; r <= Math.Min(6, rows); r++)
                    {
                        bool rowHasPartHeader = false;
                        for (int c = 1; c <= cols; c++)
                        {
                            string txt = ws.Cells[r, c].Text.Trim().ToUpper();
                            if (string.IsNullOrEmpty(txt)) continue;

                            if (partNoCol < 0 &&
                                (txt.Contains("PART") || txt.Contains("PATR") ||
                                 txt == "EVAPORATOR"  || txt.StartsWith("EVAPORATOR") ||
                                 txt == "HEATER"      || txt.StartsWith("HEATER") ||
                                 txt == "FAN"         || txt == "SWICH" || txt == "FILTER" ||
                                 txt.Contains("CONDANSOER") || txt.Contains("AC COMP")))
                            {
                                partNoCol        = c;
                                startRow         = r + 1;
                                rowHasPartHeader = true;
                            }

                            if (txt == "QTY" || txt == "QTV" || txt.Contains("QTY"))
                                if (!qtyCols.Contains(c)) qtyCols.Add(c);
                        }

                        if (rowHasPartHeader) break;
                    }

                    if (partNoCol <= 0) partNoCol = 1;
                    if (qtyCols.Count == 0)
                    {
                        if (cols >= 2) qtyCols.Add(2);
                        else continue;
                    }

                    for (int r = startRow; r <= rows; r++)
                    {
                        string partNo = ws.Cells[r, partNoCol].Text.Trim();
                        if (string.IsNullOrEmpty(partNo)) continue;

                        string upperPN = partNo.ToUpper();
                        if (IsStockHeaderOrCategory(upperPN))
                            continue;

                        if (!returnMap.TryGetValue(partNo, out double returnedQty)) continue;

                        foreach (int qtyCol in qtyCols)
                        {
                            string rawCell = ws.Cells[r, qtyCol].Text.Trim();
                            double currentQty = 0;
                            if (!string.IsNullOrEmpty(rawCell))
                            {
                                double.TryParse(CleanQtyText(rawCell), out currentQty);
                            }
                            double newQty = currentQty + returnedQty;
                            ws.Cells[r, qtyCol].Value = newQty;
                            break;
                        }
                    }
                }

                using var outputStream = new MemoryStream();
                if (isEncrypted)
                    pkg.SaveAs(outputStream, ExcelPassword);
                else
                    pkg.SaveAs(outputStream);

                outputStream.Position = 0;

                using var outFile = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.ReadWrite);
                outputStream.CopyTo(outFile);
            }
            finally
            {
                pkg?.Dispose();
                inputStream.Dispose();
            }
        }

        private static void CommitCatalogToDatabase(List<ParsedPartInfo> catalogItems)
        {
            DatabaseHelper.ExecuteTransaction((conn, trans) =>
            {
                using (var clear = new SqliteCommand("DELETE FROM InventoryCatalog;", conn, trans))
                    clear.ExecuteNonQuery();

                using var insert = new SqliteCommand(@"
                    INSERT INTO InventoryCatalog
                    (Category, DepartmentOrder, ItemOrder, PartNo, QtyInStock, SalePrice, CostPrice, Location, CarModel, BoxLabel)
                    VALUES (@category, @departmentOrder, @itemOrder, @partNo, @qty, @sale, @cost, @location, @model, @box);", conn, trans);
                insert.Parameters.Add("@category", SqliteType.Text);
                insert.Parameters.Add("@departmentOrder", SqliteType.Integer);
                insert.Parameters.Add("@itemOrder", SqliteType.Integer);
                insert.Parameters.Add("@partNo", SqliteType.Text);
                insert.Parameters.Add("@qty", SqliteType.Real);
                insert.Parameters.Add("@sale", SqliteType.Real);
                insert.Parameters.Add("@cost", SqliteType.Real);
                insert.Parameters.Add("@location", SqliteType.Text);
                insert.Parameters.Add("@model", SqliteType.Text);
                insert.Parameters.Add("@box", SqliteType.Text);
                insert.Prepare();

                foreach (var item in catalogItems)
                {
                    insert.Parameters["@category"].Value = item.Category;
                    insert.Parameters["@departmentOrder"].Value = item.DepartmentOrder;
                    insert.Parameters["@itemOrder"].Value = item.ItemOrder;
                    insert.Parameters["@partNo"].Value = item.PartNo;
                    insert.Parameters["@qty"].Value = item.CalculatedQty;
                    insert.Parameters["@sale"].Value = item.SalePrice;
                    insert.Parameters["@cost"].Value = item.CostPrice;
                    insert.Parameters["@location"].Value = item.Location;
                    insert.Parameters["@model"].Value = item.CarModel;
                    insert.Parameters["@box"].Value = item.BoxLabel;
                    insert.ExecuteNonQuery();
                }
            });
        }

        public static void CommitSyncToDatabase(
            List<ParsedPartInfo> existingParts,
            List<ParsedPartInfo> newParts)
        {
            DatabaseHelper.ExecuteTransaction((conn, trans) =>
            {
                using (var createTemp = new SqliteCommand(
                    "CREATE TEMP TABLE IF NOT EXISTS CurrentSyncParts (PartNo TEXT PRIMARY KEY); DELETE FROM CurrentSyncParts;", conn, trans))
                {
                    createTemp.ExecuteNonQuery();
                }

                using (var markCurrent = new SqliteCommand(
                    "INSERT OR IGNORE INTO CurrentSyncParts(PartNo) VALUES (@partNo);", conn, trans))
                {
                    var partNo = markCurrent.Parameters.Add("@partNo", SqliteType.Text);
                    markCurrent.Prepare();
                    foreach (var part in existingParts.Concat(newParts))
                    {
                        partNo.Value = part.PartNo;
                        markCurrent.ExecuteNonQuery();
                    }
                }

                using (var removeStale = new SqliteCommand(
                    "DELETE FROM Parts WHERE PartNo NOT IN (SELECT PartNo FROM CurrentSyncParts);", conn, trans))
                {
                    removeStale.ExecuteNonQuery();
                }

                using var upsertPart = new SqliteCommand(@"
                    INSERT INTO Parts
                    (PartNo, Description, Category, Prefix, QtyInStock, CostPrice, SalePrice, Location, CarModel, LastSyncedAt, LastUpdatedAt)
                    VALUES
                    (@partNo, @desc, @cat, @prefix, @qty, @cost, @sale, @loc, @model, @synced, @synced)
                    ON CONFLICT(PartNo) DO UPDATE SET
                        Description = excluded.Description,
                        Category = excluded.Category,
                        Prefix = excluded.Prefix,
                        QtyInStock = excluded.QtyInStock,
                        CostPrice = excluded.CostPrice,
                        SalePrice = excluded.SalePrice,
                        Location = excluded.Location,
                        CarModel = excluded.CarModel,
                        LastSyncedAt = excluded.LastSyncedAt;", conn, trans);

                upsertPart.Parameters.Add("@partNo", SqliteType.Text);
                upsertPart.Parameters.Add("@desc", SqliteType.Text);
                upsertPart.Parameters.Add("@cat", SqliteType.Text);
                upsertPart.Parameters.Add("@prefix", SqliteType.Text);
                upsertPart.Parameters.Add("@qty", SqliteType.Real);
                upsertPart.Parameters.Add("@cost", SqliteType.Real);
                upsertPart.Parameters.Add("@sale", SqliteType.Real);
                upsertPart.Parameters.Add("@loc", SqliteType.Text);
                upsertPart.Parameters.Add("@model", SqliteType.Text);
                upsertPart.Parameters.Add("@synced", SqliteType.Text);
                upsertPart.Prepare();

                string syncedAt = DateTime.UtcNow.ToString("o");
                foreach (var part in existingParts.Concat(newParts))
                {
                    upsertPart.Parameters["@partNo"].Value = part.PartNo;
                    upsertPart.Parameters["@desc"].Value = part.Description;
                    upsertPart.Parameters["@cat"].Value = part.Category;
                    upsertPart.Parameters["@prefix"].Value = part.Prefix;
                    upsertPart.Parameters["@qty"].Value = part.CalculatedQty;
                    upsertPart.Parameters["@cost"].Value = part.CostPrice;
                    upsertPart.Parameters["@sale"].Value = part.SalePrice;
                    upsertPart.Parameters["@loc"].Value = part.Location;
                    upsertPart.Parameters["@model"].Value = part.CarModel;
                    upsertPart.Parameters["@synced"].Value = syncedAt;
                    upsertPart.ExecuteNonQuery();
                }
            });
        }

        private static void WriteWorkbookBytesWithRetry(string filePath, byte[] workbookBytes)
        {
            const int maxAttempts = 4;
            Exception? lastError = null;

            for (int attempt = 1; attempt <= maxAttempts; attempt++)
            {
                try
                {
                    using var outFile = new FileStream(filePath, FileMode.Open, FileAccess.Write, FileShare.ReadWrite);
                    outFile.SetLength(0);
                    outFile.Write(workbookBytes, 0, workbookBytes.Length);
                    outFile.Flush(flushToDisk: true);
                    return;
                }
                catch (IOException ex)
                {
                    lastError = ex;
                }
                catch (UnauthorizedAccessException ex)
                {
                    lastError = ex;
                }

                if (attempt < maxAttempts)
                    System.Threading.Thread.Sleep(attempt * 300);
            }

            throw new IOException(
                "The stock workbook is still locked after several write attempts. " +
                "Please save the workbook in Excel and try again.", lastError);
        }

        private static ExcelPackage OpenProtected(string filePath)
        {
            MemoryStream fileStream;
            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                fileStream = new MemoryStream();
                fs.CopyTo(fileStream);
                fileStream.Position = 0;
            }

            ExcelPackage? pkg = null;
            try
            {
                pkg = new ExcelPackage(fileStream);
                _ = pkg.Workbook.Worksheets.Count;
                return pkg;
            }
            catch
            {
                if (pkg != null)
                {
                    try { pkg.Dispose(); } catch { }
                }
                fileStream.Position = 0;
                return new ExcelPackage(fileStream, ExcelPassword);
            }
        }
    }

    public record InventorySyncResult(int UpdatedCount, int ImportedCount)
    {
        public int TotalCount => UpdatedCount + ImportedCount;
    }
}
