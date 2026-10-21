using System.Windows;
using GulfMasters.ViewModels;

namespace GulfMasters.Views
{
    public partial class PartReturnWindow : Window
    {
        private readonly PartReturnViewModel _vm;

        public PartReturnWindow(int customerID, string customerName, string currentUsername)
        {
            _vm = new PartReturnViewModel(customerID, customerName, currentUsername);

            InitializeComponent();

            DataContext = _vm;

            _vm.ReturnCompleted += (_, _) => Close();
        }

        private void OnCancelClick(object sender, RoutedEventArgs e)
            => Close();

        private void OnRefundTypeCash(object sender, RoutedEventArgs e)
            => _vm.RefundType = "Cash";

        private void OnRefundTypeDebt(object sender, RoutedEventArgs e)
            => _vm.RefundType = "DebtReduction";
    }
}
