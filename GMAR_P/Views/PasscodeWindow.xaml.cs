using System;
using System.Windows;

namespace GulfMasters.Views
{
    public partial class PasscodeWindow : Window
    {
        private const string CorrectPasscode = "GMAR6H6F7V";

        public PasscodeWindow()
        {
            InitializeComponent();
            Loaded += (s, e) =>
            {
                CodeInput.Focus();
            };
        }

        private void OnUnlockClick(object sender, RoutedEventArgs e)
        {
            ValidatePasscode();
        }

        private void ValidatePasscode()
        {
            if (CodeInput.Password == CorrectPasscode)
            {
                DialogResult = true;
                Close();
            }
            else
            {
                MessageBox.Show(
                    "كلمة المرور غير صحيحة، يرجى المحاولة مرة أخرى!\nIncorrect password! Please try again.",
                    "خطأ في التحقق / Access Denied",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);

                CodeInput.Password = string.Empty;
                CodeInput.Focus();
            }
        }

        private void OnCancelClick(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }
    }
}
