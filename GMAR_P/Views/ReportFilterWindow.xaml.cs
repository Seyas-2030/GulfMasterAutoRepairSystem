using System;
using System.Collections.Generic;
using System.Windows;
using GulfMasters.Reports;

namespace GulfMasters.Views
{
    public partial class ReportFilterWindow : Window
    {
        public string SelectedPeriod { get; private set; } = string.Empty;

        public ReportFilterWindow(string periodType)
        {
            InitializeComponent();

            // Populate combo box with periods found in DB
            List<string> periods = ReportExporter.FetchAvailablePeriods(periodType);
            
            // Format periods nicely for the dropdown
            foreach (var p in periods)
            {
                PeriodCombo.Items.Add(p);
            }

            if (PeriodCombo.Items.Count > 0)
            {
                PeriodCombo.SelectedIndex = 0;
            }
            else
            {
                MessageBox.Show("لا توجد فواتير مقفلة متوفرة لهذه الفترة!\nNo locked invoices found for this period type.",
                                "تنبيه / Notice", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void OnExportClick(object sender, RoutedEventArgs e)
        {
            if (PeriodCombo.SelectedItem == null)
            {
                MessageBox.Show("الرجاء اختيار فترة أولاً / Please select a period first.", 
                                "تنبيه / Warning", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            SelectedPeriod = PeriodCombo.SelectedItem.ToString() ?? string.Empty;
            DialogResult = true;
            Close();
        }

        private void OnCancelClick(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }
    }
}
