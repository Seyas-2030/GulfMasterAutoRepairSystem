using System.Windows;
using GulfMasters.ViewModels;

namespace GulfMasters.Views
{
    public partial class InvoiceWindow : Window
    {
        public InvoiceWindow(int jobCardId, string? stockFilePath = null)
        {
            InitializeComponent();
            DataContext = new InvoiceViewModel(jobCardId, stockFilePath);
        }
    }
}
