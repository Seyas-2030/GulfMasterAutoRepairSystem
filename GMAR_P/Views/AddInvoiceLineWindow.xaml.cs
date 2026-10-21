using System;
using System.Collections.Generic;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using GulfMasters.Inventory;
using GulfMasters.ViewModels;
using GulfMasters.Database;
using Microsoft.Data.Sqlite;

namespace GulfMasters.Views
{
    public partial class AddInvoiceLineWindow : Window
    {
        private readonly string? _stockFilePath;
        public InvoiceLineSelection? Selection { get; private set; }

        public AddInvoiceLineWindow(string? stockFilePath)
        {
            InitializeComponent();
            _stockFilePath = stockFilePath;
            LoadDepartments();
        }

        private void LoadDepartments()
        {
            try
            {
                DepartmentCombo.ItemsSource = InventoryCatalogService.GetDepartments();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Could not read stock file: {ex.Message}", "Stock file error", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void OnSelectionTypeChanged(object sender, RoutedEventArgs e)
        {
            if (ServicePanel == null || PartPanel == null) return;
            ServicePanel.Visibility = ServiceOption.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            PartPanel.Visibility = PartOption.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        }

        private void OnDepartmentChanged(object sender, SelectionChangedEventArgs e)
        {
            PartCombo.ItemsSource = null;
            if (DepartmentCombo.SelectedItem is not string department) return;

            var options = new List<TechPartOption>();
            foreach (var stockPart in InventoryCatalogService.GetPartsForCategory(department))
            {
                var part = new TechPartOption
                {
                    PartNo = stockPart.PartNo,
                    Model = stockPart.Model,
                    BoxLabel = stockPart.BoxLabel,
                    Location = stockPart.Location,
                    Qty = stockPart.Qty,
                    SalePrice = stockPart.SalePrice,
                    CostPrice = stockPart.CostPrice
                };
                string boxPrefix = string.IsNullOrEmpty(part.BoxLabel) ? "" : $"[{part.BoxLabel}] ";
                string qtyStr = $" (Qty: {stockPart.Qty})";
                string price = part.SalePrice > 0 ? $" — {part.SalePrice:F2} QAR" : string.Empty;
                string modelStr = string.IsNullOrEmpty(part.Model) ? "" : $" — {part.Model}";
                string locStr = string.IsNullOrEmpty(part.Location) ? "" : $" — Loc: {part.Location}";

                part.DisplayLabel = $"{boxPrefix}{part.PartNo}{modelStr}{locStr}{qtyStr}{price}";
                options.Add(part);
            }
            PartCombo.ItemsSource = options;
        }

        private void OnPartChanged(object sender, SelectionChangedEventArgs e)
        {
            if (PartCombo.SelectedItem is TechPartOption part)
                PartPriceBox.Text = part.SalePrice.ToString("F2", CultureInfo.InvariantCulture);
        }

        private void OnAddClick(object sender, RoutedEventArgs e)
        {
            if (ServiceOption.IsChecked == true)
            {
                if (string.IsNullOrWhiteSpace(ServiceDescriptionBox.Text))
                {
                    MessageBox.Show("Enter a service description / أدخل وصف الخدمة.", "Required", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                Selection = new InvoiceLineSelection(ServiceDescriptionBox.Text.Trim(), ReadPositive(ServiceQtyBox, 1), ReadNumber(ServicePriceBox), 0, null);
            }
            else
            {
                if (PartCombo.SelectedItem is not TechPartOption part)
                {
                    MessageBox.Show("Select a stock part / اختر قطعة من المخزون.", "Required", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
                Selection = new InvoiceLineSelection(part.DisplayLabel, ReadPositive(PartQtyBox, 1), ReadNumber(PartPriceBox), part.CostPrice, part.PartNo);
            }

            DialogResult = true;
        }

        private static double ReadNumber(TextBox textBox) =>
            double.TryParse(textBox.Text, NumberStyles.Number, CultureInfo.CurrentCulture, out var value) ||
            double.TryParse(textBox.Text, NumberStyles.Number, CultureInfo.InvariantCulture, out value) ? value : 0;

        private static double ReadPositive(TextBox textBox, double fallback)
        {
            double value = ReadNumber(textBox);
            return value > 0 ? value : fallback;
        }
    }

    public record InvoiceLineSelection(string Description, double Qty, double UnitPrice, double UnitCostPrice, string? SourceServiceKey);
}
