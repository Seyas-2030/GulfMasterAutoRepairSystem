using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Windows;
using System.Windows.Input;
using Microsoft.Data.Sqlite;
using GulfMasters.MVVM;
using GulfMasters.Database;
using GulfMasters.Models;
using GulfMasters.Inventory;

namespace GulfMasters.ViewModels
{
    public class CustomerInvoiceOption : ViewModelBase
    {
        public int InvoiceID { get; set; }
        public string InvoiceNo { get; set; } = string.Empty;
        public string CreatedAt { get; set; } = string.Empty;
        public double GrandTotal { get; set; }
        public double PaidAmount { get; set; }
        public double RemainingDebt { get; set; }
        public string PaymentMethod { get; set; } = string.Empty;
        public int TotalReturnsCount { get; set; }
        public string StatusText => TotalReturnsCount > 0 ? $"🔄 يوجد {TotalReturnsCount} إرجاع سابق" : "✔️ جاهزة للاسترجاع";
    }

    public class InvoiceLineReturnItemViewModel : ViewModelBase
    {
        private readonly Action _onQuantityOrSelectionChanged;

        public int LineID { get; set; }
        public int InvoiceID { get; set; }
        public string Description { get; set; } = string.Empty;
        public string PartNo { get; set; } = string.Empty;
        public double SoldQty { get; set; }
        public double PreviousReturnedQty { get; set; }
        public double AvailableReturnQty => Math.Max(0.0, SoldQty - PreviousReturnedQty);

        /// <summary>
        /// Unit Selling Price AS REGISTERED IN THE ORIGINAL INVOICE ONLY.
        /// </summary>
        public double UnitPrice { get; set; }
        public double UnitCostPrice { get; set; }

        private bool _isSelected;
        public bool IsSelected
        {
            get => _isSelected;
            set
            {
                if (SetProperty(ref _isSelected, value))
                {
                    _onQuantityOrSelectionChanged?.Invoke();
                }
            }
        }

        private double _returnQty = 1.0;
        public double ReturnQty
        {
            get => _returnQty;
            set
            {
                double val = Math.Max(0.0, Math.Min(value, AvailableReturnQty));
                if (SetProperty(ref _returnQty, val))
                {
                    OnPropertyChanged(nameof(LineRefundTotal));
                    _onQuantityOrSelectionChanged?.Invoke();
                }
            }
        }

        public double LineRefundTotal => IsSelected ? Math.Round(ReturnQty * UnitPrice, 2) : 0.0;
        public bool CanBeReturned => AvailableReturnQty > 0;

        public InvoiceLineReturnItemViewModel(Action onQuantityOrSelectionChanged)
        {
            _onQuantityOrSelectionChanged = onQuantityOrSelectionChanged;
        }
    }

    public class PartReturnViewModel : ViewModelBase
    {
        // ── Injected context ─────────────────────────────────────────────
        private readonly int    _customerID;
        private readonly string _customerName;
        public  readonly string CurrentUsername;

        // ── Step Navigation ──────────────────────────────────────────────
        private bool _isStep1InvoicesList = true;
        public bool IsStep1InvoicesList
        {
            get => _isStep1InvoicesList;
            set
            {
                if (SetProperty(ref _isStep1InvoicesList, value))
                    OnPropertyChanged(nameof(IsStep2InvoiceDetails));
            }
        }
        public bool IsStep2InvoiceDetails => !_isStep1InvoicesList;

        // ── Collections & State ──────────────────────────────────────────
        public ObservableCollection<CustomerInvoiceOption> CustomerInvoices { get; } = new();
        public ObservableCollection<InvoiceLineReturnItemViewModel> InvoiceLines { get; } = new();

        private CustomerInvoiceOption? _selectedInvoice;
        public CustomerInvoiceOption? SelectedInvoice
        {
            get => _selectedInvoice;
            set => SetProperty(ref _selectedInvoice, value);
        }

        private double _totalRefundAmount;
        public double TotalRefundAmount
        {
            get => _totalRefundAmount;
            set => SetProperty(ref _totalRefundAmount, value);
        }

        private string _refundType = "Cash"; // Cash | DebtReduction
        public string RefundType
        {
            get => _refundType;
            set => SetProperty(ref _refundType, value);
        }

        private string _notes = string.Empty;
        public string Notes
        {
            get => _notes;
            set => SetProperty(ref _notes, value);
        }

        private string _statusMsg = string.Empty;
        public string StatusMsg
        {
            get => _statusMsg;
            set => SetProperty(ref _statusMsg, value);
        }

        private string _statusColor = "Transparent";
        public string StatusColor
        {
            get => _statusColor;
            set => SetProperty(ref _statusColor, value);
        }

        private bool _hasInvoices;
        public bool HasInvoices
        {
            get => _hasInvoices;
            set => SetProperty(ref _hasInvoices, value);
        }

        public string CustomerDisplay => $"{_customerName}  (رقم العميل: {_customerID})";

        // ── Commands ─────────────────────────────────────────────────────
        public ICommand SelectInvoiceCommand   { get; }
        public ICommand BackToInvoicesCommand  { get; }
        public ICommand ConfirmReturnCommand   { get; }

        // ── Constructor ──────────────────────────────────────────────────
        public PartReturnViewModel(int customerID, string customerName, string currentUsername)
        {
            _customerID   = customerID;
            _customerName = customerName;
            CurrentUsername = currentUsername;

            SelectInvoiceCommand  = new RelayCommand(p => SelectInvoice(p as CustomerInvoiceOption));
            BackToInvoicesCommand = new RelayCommand(_ => BackToInvoicesList());
            ConfirmReturnCommand  = new RelayCommand(_ => ExecuteReturn(), _ => CanConfirm());

            LoadCustomerInvoices();
        }

        // ── Step 1: Load all locked invoices for this customer ───────────
        public void LoadCustomerInvoices()
        {
            CustomerInvoices.Clear();
            IsStep1InvoicesList = true;

            string query = @"
                SELECT i.InvoiceID, i.InvoiceNo, i.CreatedAt, i.GrandTotal, i.PaidAmount,
                       (i.GrandTotal - i.PaidAmount) AS RemainingDebt,
                       i.PaymentMethod,
                       IFNULL(r.TotalReturnsCount, 0) AS TotalReturnsCount
                FROM Invoices i
                LEFT JOIN (
                    SELECT InvoiceID, COUNT(ReturnID) AS TotalReturnsCount
                    FROM PartReturns
                    GROUP BY InvoiceID
                ) r ON r.InvoiceID = i.InvoiceID
                WHERE i.CustomerID = @cid AND i.IsLocked = 1
                ORDER BY i.InvoiceID DESC;";

            var invoices = DatabaseHelper.ExecuteQuery(query, reader => new CustomerInvoiceOption
            {
                InvoiceID         = Convert.ToInt32(reader["InvoiceID"]),
                InvoiceNo         = reader["InvoiceNo"]?.ToString() ?? string.Empty,
                CreatedAt         = reader["CreatedAt"]?.ToString() ?? string.Empty,
                GrandTotal        = Convert.ToDouble(reader["GrandTotal"]),
                PaidAmount        = Convert.ToDouble(reader["PaidAmount"]),
                RemainingDebt     = Convert.ToDouble(reader["RemainingDebt"]),
                PaymentMethod     = reader["PaymentMethod"]?.ToString() ?? string.Empty,
                TotalReturnsCount = Convert.ToInt32(reader["TotalReturnsCount"])
            }, new SqliteParameter("@cid", _customerID));

            foreach (var inv in invoices)
            {
                CustomerInvoices.Add(inv);
            }

            HasInvoices = CustomerInvoices.Count > 0;
            if (!HasInvoices)
            {
                StatusMsg = "❌ لا توجد فواتير مسجلة لهذا العميل / No invoices found for this customer";
                StatusColor = "#E74C3C";
            }
            else
            {
                StatusMsg = $"✔️ تم العثور على {CustomerInvoices.Count} فاتورة للعميل. الرجاء اختيار الفاتورة المطلوبة.";
                StatusColor = "#27AE60";
            }
        }

        // ── Step 2: Select invoice and load original invoice lines ────────
        private void SelectInvoice(CustomerInvoiceOption? invoice)
        {
            if (invoice == null) return;
            SelectedInvoice = invoice;

            InvoiceLines.Clear();

            string query = @"
                SELECT il.LineID, il.InvoiceID, il.Description, il.SourceServiceKey, il.Qty, il.UnitPrice, il.UnitCostPrice, il.FinalLineTotal,
                       IFNULL(r.PreviousReturnedQty, 0.0) AS PreviousReturnedQty
                FROM InvoiceLines il
                LEFT JOIN (
                    SELECT LineID, InvoiceID, PartNo, SUM(QtyReturned) AS PreviousReturnedQty
                    FROM PartReturns
                    GROUP BY LineID, InvoiceID, PartNo
                ) r ON (r.LineID = il.LineID) OR (r.LineID IS NULL AND r.InvoiceID = il.InvoiceID AND LOWER(r.PartNo) = LOWER(il.SourceServiceKey))
                WHERE il.InvoiceID = @invID
                ORDER BY il.SortOrder, il.LineID;";

            var lines = DatabaseHelper.ExecuteQuery(query, reader =>
            {
                double soldQty = Convert.ToDouble(reader["Qty"]);
                double finalTotal = Convert.ToDouble(reader["FinalLineTotal"]);
                double originalUnitPrice = Convert.ToDouble(reader["UnitPrice"]);

                // 🌟 CRITICAL RULE: Use Unit Selling Price AS REGISTERED IN THE ORIGINAL INVOICE ONLY
                double sellingUnitPrice = finalTotal > 0 && soldQty > 0
                    ? (finalTotal / soldQty)
                    : originalUnitPrice;

                string rawPartNo = reader["SourceServiceKey"]?.ToString() ?? string.Empty;
                string desc = reader["Description"]?.ToString() ?? string.Empty;

                var item = new InvoiceLineReturnItemViewModel(RecalculateTotalRefund)
                {
                    LineID = Convert.ToInt32(reader["LineID"]),
                    InvoiceID = Convert.ToInt32(reader["InvoiceID"]),
                    Description = desc,
                    PartNo = !string.IsNullOrWhiteSpace(rawPartNo) ? rawPartNo : desc,
                    SoldQty = soldQty,
                    PreviousReturnedQty = Convert.ToDouble(reader["PreviousReturnedQty"]),
                    UnitPrice = Math.Round(sellingUnitPrice, 2),
                    UnitCostPrice = Convert.ToDouble(reader["UnitCostPrice"])
                };

                // Auto-set return quantity to available returnable quantity if > 0
                item.ReturnQty = item.AvailableReturnQty >= 1.0 ? 1.0 : item.AvailableReturnQty;
                return item;
            }, new SqliteParameter("@invID", invoice.InvoiceID));

            foreach (var l in lines)
            {
                InvoiceLines.Add(l);
            }

            RecalculateTotalRefund();
            IsStep1InvoicesList = false;

            StatusMsg = $"📋 تفاصيل الفاتورة ({invoice.InvoiceNo}) — جميع الأسعار الظاهرة هي أسعار البيع الأصلية بالفاتورة.";
            StatusColor = "#2980B9";
        }

        private void BackToInvoicesList()
        {
            IsStep1InvoicesList = true;
            SelectedInvoice = null;
            InvoiceLines.Clear();
            TotalRefundAmount = 0.0;
            StatusMsg = $"✔️ تم العثور على {CustomerInvoices.Count} فاتورة للعميل. الرجاء اختيار الفاتورة المطلوبة.";
            StatusColor = "#27AE60";
        }

        private void RecalculateTotalRefund()
        {
            double sum = 0.0;
            foreach (var item in InvoiceLines)
            {
                if (item.IsSelected && item.CanBeReturned)
                {
                    sum += item.LineRefundTotal;
                }
            }
            TotalRefundAmount = Math.Round(sum, 2);
        }

        private bool CanConfirm()
        {
            return SelectedInvoice != null &&
                   InvoiceLines.Any(l => l.IsSelected && l.CanBeReturned && l.ReturnQty > 0) &&
                   TotalRefundAmount > 0;
        }

        // ── Core Transaction: Execute Return ──────────────────────────────
        private async void ExecuteReturn()
        {
            if (!CanConfirm() || SelectedInvoice == null) return;

            var itemsToReturn = InvoiceLines
                .Where(l => l.IsSelected && l.CanBeReturned && l.ReturnQty > 0)
                .ToList();

            if (itemsToReturn.Count == 0)
            {
                MessageBox.Show("يرجى تحديد قطعة واحدة على الأقل للاسترجاع / Please select at least one item to return.",
                    "تنبيه / Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // Validation: Ensure return qty does not exceed available returnable qty
            foreach (var item in itemsToReturn)
            {
                if (item.ReturnQty > item.AvailableReturnQty)
                {
                    MessageBox.Show(
                        $"الكمية المطلوب استرجاعها للقطعة ({item.Description}) أكبر من الكمية القابلة للاسترجاع!\n" +
                        $"الكمية المتاحة للاسترجاع: {item.AvailableReturnQty}\nالكمية المطلوبة: {item.ReturnQty}",
                        "خطأ / Validation Error", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
            }

            string now = DateTime.UtcNow.ToString("o");
            string invoiceNoCleaned = SelectedInvoice.InvoiceNo;
            string notesCleaned = Notes.Trim();

            try
            {
                DatabaseHelper.ExecuteTransaction((conn, trans) =>
                {
                    foreach (var item in itemsToReturn)
                    {
                        double lineRefund = Math.Round(item.ReturnQty * item.UnitPrice, 2);
                        string partNoCleaned = item.PartNo.Trim();

                        string autoNote = string.IsNullOrEmpty(notesCleaned)
                            ? $"إرجاع {item.ReturnQty} × {partNoCleaned} — فاتورة: {invoiceNoCleaned}"
                            : notesCleaned;

                        // 1. Resolve legacy PartID for foreign key linking if exists
                        object? partIdObj = DBNull.Value;
                        using (var checkPartCmd = new SqliteCommand(
                            "SELECT PartID FROM Parts WHERE LOWER(PartNo) = LOWER(@pno) LIMIT 1;", conn, trans))
                        {
                            checkPartCmd.Parameters.AddWithValue("@pno", partNoCleaned);
                            var pRes = checkPartCmd.ExecuteScalar();
                            if (pRes is long pId) partIdObj = pId;
                        }

                        // 2. Insert into PartReturns table with LineID and Selling Unit Price from invoice!
                        using (var cmd = new SqliteCommand(@"
                            INSERT INTO PartReturns
                                (InvoiceID, InvoiceNo, CustomerID, PartID, PartNo, LineID,
                                 QtyReturned, UnitPrice, RefundAmount, RefundType,
                                 ProcessedBy, ProcessedAt, Notes)
                            VALUES
                                (@invID, @invNo, @cid, @partID, @partNo, @lineID,
                                 @qty, @price, @refund, @rtype,
                                 @user, @at, @notes);",
                            conn, trans))
                        {
                            cmd.Parameters.AddWithValue("@invID",   SelectedInvoice.InvoiceID);
                            cmd.Parameters.AddWithValue("@invNo",   invoiceNoCleaned);
                            cmd.Parameters.AddWithValue("@cid",     _customerID);
                            cmd.Parameters.AddWithValue("@partID",  partIdObj);
                            cmd.Parameters.AddWithValue("@partNo",  partNoCleaned);
                            cmd.Parameters.AddWithValue("@lineID",  item.LineID);
                            cmd.Parameters.AddWithValue("@qty",     item.ReturnQty);
                            cmd.Parameters.AddWithValue("@price",   item.UnitPrice); // Selling price from invoice!
                            cmd.Parameters.AddWithValue("@refund",  lineRefund);
                            cmd.Parameters.AddWithValue("@rtype",   RefundType);
                            cmd.Parameters.AddWithValue("@user",    CurrentUsername);
                            cmd.Parameters.AddWithValue("@at",      now);
                            cmd.Parameters.AddWithValue("@notes",   autoNote);
                            cmd.ExecuteNonQuery();
                        }

                        // 3. Restore stock in SQLite tables
                        using (var cmd = new SqliteCommand(
                            "UPDATE InventoryCatalog SET QtyInStock = QtyInStock + @qty WHERE LOWER(PartNo) = LOWER(@pno);",
                            conn, trans))
                        {
                            cmd.Parameters.AddWithValue("@qty", item.ReturnQty);
                            cmd.Parameters.AddWithValue("@pno", partNoCleaned);
                            cmd.ExecuteNonQuery();
                        }

                        using (var cmd2 = new SqliteCommand(
                            "UPDATE Parts SET QtyInStock = QtyInStock + @qty WHERE LOWER(PartNo) = LOWER(@pno);",
                            conn, trans))
                        {
                            cmd2.Parameters.AddWithValue("@qty", item.ReturnQty);
                            cmd2.Parameters.AddWithValue("@pno", partNoCleaned);
                            cmd2.ExecuteNonQuery();
                        }

                        // Update RAM Memory Cache in 0ms
                        StockMemoryCache.AddStockInMemory(partNoCleaned, item.ReturnQty);
                    }

                    // 4. Financial Reversal (Cash Payment or Debt Reduction)
                    if (RefundType == "Cash")
                    {
                        using var cmd = new SqliteCommand(@"
                            INSERT INTO Payments
                                (CustomerID, InvoiceID, Amount, PaymentType, ReceivedBy, ReceivedAt, Notes)
                            VALUES
                                (@cid, @invID, @amt, 'Cash', @user, @at, @notes);",
                            conn, trans);

                        cmd.Parameters.AddWithValue("@cid",   _customerID);
                        cmd.Parameters.AddWithValue("@invID", SelectedInvoice.InvoiceID);
                        cmd.Parameters.AddWithValue("@amt",   -TotalRefundAmount); // NEGATIVE = Cash out
                        cmd.Parameters.AddWithValue("@user",  CurrentUsername);
                        cmd.Parameters.AddWithValue("@at",    now);
                        cmd.Parameters.AddWithValue("@notes", $"PART_RETURN | فاتورة: {invoiceNoCleaned}");
                        cmd.ExecuteNonQuery();
                    }
                    else
                    {
                        using var cmd = new SqliteCommand(
                            "UPDATE Customers SET TotalDebt = MAX(0, TotalDebt - @amt) WHERE CustomerID = @cid;",
                            conn, trans);
                        cmd.Parameters.AddWithValue("@amt", TotalRefundAmount);
                        cmd.Parameters.AddWithValue("@cid", _customerID);
                        cmd.ExecuteNonQuery();
                    }

                    // 5. Audit Trail entry
                    using (var cmd = new SqliteCommand(@"
                        INSERT INTO AuditTrail
                            (ActionType, EntityType, EntityID, Description,
                             OldValue, NewValue, UserName, Timestamp)
                        VALUES
                            ('PART_RETURN', 'Customer', @cid, @desc,
                             @old, @new, @user, @time);",
                        conn, trans))
                    {
                        string itemsSummary = string.Join(", ", itemsToReturn.Select(i => $"{i.ReturnQty}× {i.PartNo} (@ {i.UnitPrice:F2} QAR)"));
                        cmd.Parameters.AddWithValue("@cid",  _customerID);
                        cmd.Parameters.AddWithValue("@desc", $"Part return for Invoice {invoiceNoCleaned}: {itemsSummary} | Total Refund: {TotalRefundAmount:F2} QAR ({RefundType})");
                        cmd.Parameters.AddWithValue("@old",  $"Invoice {invoiceNoCleaned}");
                        cmd.Parameters.AddWithValue("@new",  $"TotalRefundAmount={TotalRefundAmount:F2}, RefundType={RefundType}");
                        cmd.Parameters.AddWithValue("@user", CurrentUsername);
                        cmd.Parameters.AddWithValue("@time", now);
                        cmd.ExecuteNonQuery();
                    }
                });

                // 6. Background Excel Stock Write-Back
                string? stockFilePath = DatabaseInitializer.GetSetting("StockFilePath");
                if (!string.IsNullOrEmpty(stockFilePath) && System.IO.File.Exists(stockFilePath))
                {
                    try
                    {
                        var returnsMap = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
                        foreach (var item in itemsToReturn)
                        {
                            if (!returnsMap.ContainsKey(item.PartNo)) returnsMap[item.PartNo] = 0;
                            returnsMap[item.PartNo] += item.ReturnQty;
                        }

                        await System.Threading.Tasks.Task.Run(() => PartsSyncEngine.WriteBackStockReturns(stockFilePath, returnsMap));
                    }
                    catch (Exception exWb)
                    {
                        MessageBox.Show($"تحذير: تعذّر تحديث ملف الإكسل خلفياً: {exWb.Message}",
                            "تحذير / Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                }

                // 7. Success confirmation message
                string refundTypeAr = RefundType == "Cash"
                    ? $"تم خصم {TotalRefundAmount:F2} ر.ق من الصندوق وإعادة القطع للمخزون."
                    : $"تم خصم {TotalRefundAmount:F2} ر.ق من مديونية العميل وإعادة القطع للمخزون.";

                string returnedItemsListAr = string.Join("\n", itemsToReturn.Select(i => $"  • {i.Description} ({i.PartNo}): كمية {i.ReturnQty} × {i.UnitPrice:F2} ر.ق = {i.LineRefundTotal:F2} ر.ق"));

                MessageBox.Show(
                    $"✅ تمت عملية استرجاع القطع بنجاح!\n{refundTypeAr}\n\n" +
                    $"بيانات الاسترجاع من الفاتورة ({invoiceNoCleaned}):\n" +
                    $"{returnedItemsListAr}\n\n" +
                    $"إجمالي مبلغ الاسترجاع (بسعر البيع بالفاتورة): {TotalRefundAmount:F2} QAR",
                    "نجاح الاسترجاع / Return Successful",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);

                // Close dialog
                ReturnCompleted?.Invoke(this, EventArgs.Empty);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"فشل تنفيذ الاسترجاع: {ex.Message}", "خطأ / Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        public event EventHandler? ReturnCompleted;
    }
}
