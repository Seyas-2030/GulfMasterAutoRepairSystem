using DocumentFormat.OpenXml.Bibliography;
using GulfMasters.Database;
using GulfMasters.ViewModels;
using GulfMasters.Views;
using Microsoft.Data.Sqlite;
using System;
using System.Windows;

// تم تعديل مساحة الاسم هنا لتطابق الـ XAML تماماً وتُحل مشكلة InitializeComponent والدوال الثلاث
namespace GulfMasters.Views
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
            DataContext = new MainViewModel();
        }


        private async void OnOpenSyncClick(object sender, RoutedEventArgs e)
        {
            string? path = await Inventory.LiveInventorySync
                .ChooseAndSynchronize(this);


            if (path != null)
            {
                MessageBox.Show(
                    "تم الاستيراد بنجاح / The sync successfully",
                    "نجاح",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
        }

        private void OnOpenAdminClick(object sender, RoutedEventArgs e)
        {
            var auth = new PasscodeWindow
            {
                Owner = this
            };

            if (auth.ShowDialog() == true)
            {
                var adminWin = new AdminDashboardWindow
                {
                    Owner = this
                };
                adminWin.ShowDialog();
            }
        }
        private void OnReturnPartClick(object sender, RoutedEventArgs e)
        {
            if (DataContext is not MainViewModel vm) return;

            // Guard: we should only reach here if IsCustomerFound == true
            if (!vm.IsCustomerFound)
            {
                MessageBox.Show(
                    "يرجى البحث عن العميل أولاً / Please search for a customer first.",
                    "No Customer / لا يوجد عميل",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // Expose the current customer ID via a public property on the VM
            int    custID   = vm.CurrentCustomerID;
            string custName = vm.CustomerName;
            string user     = vm.CurrentUsername ?? "admin";

            var returnWin = new PartReturnWindow(custID, custName, user)
            {
                Owner = this
            };
            returnWin.ShowDialog();
        }
    }
}
