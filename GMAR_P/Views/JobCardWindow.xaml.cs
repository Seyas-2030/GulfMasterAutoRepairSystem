using System.Windows;
using GulfMasters.ViewModels;

namespace GulfMasters.Views
{
    public partial class JobCardWindow : Window
    {
        public JobCardWindow(int customerId)
        {
            InitializeComponent();
            DataContext = new JobCardViewModel(customerId);
        }
    }
}
