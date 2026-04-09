using System.Windows;
using System.Windows.Media.Imaging;
using Wpf.Ui.Controls;

namespace SmartExcel.UI;

public partial class MainWindow : FluentWindow
{
    public MainWindow()
    {
        InitializeComponent();
        // LoadProfessionalBranding(); // Temporarily disabled to debug crash
        
        // Focus the CellEditor when editing starts
        var vm = (ViewModels.ExcelViewModel)DataContext;
        vm.PropertyChanged += (s, e) =>
        {
            if (e.PropertyName == nameof(ViewModels.ExcelViewModel.IsEditing) && vm.IsEditing)
            {
                // Must be done after the TextBox becomes visible
                Dispatcher.BeginInvoke(new Action(() => 
                {
                    CellEditor.Focus();
                    CellEditor.SelectAll();
                }), System.Windows.Threading.DispatcherPriority.Input);
            }
        };
    }

    private void LoadProfessionalBranding()
    {
        /* Temporarily disabled to debug crash
        try
        {
            string logoPath = @"C:\Users\Andres Taki\.gemini\antigravity\brain\143da214-fa44-403e-9cae-fcc3cd1616ef\smartexcel_icon_app_1775702236395.png";
            string welcomePath = @"C:\Users\Andres Taki\.gemini\antigravity\brain\143da214-fa44-403e-9cae-fcc3cd1616ef\smartexcel_dashboard_brand_1775703867303.png";

            if (System.IO.File.Exists(logoPath))
            {
                AppLogo.Source = new BitmapImage(new Uri(logoPath));
                AppLogo.Visibility = Visibility.Visible;
                FallbackLogo.Visibility = Visibility.Collapsed;
            }

            if (System.IO.File.Exists(welcomePath))
            {
                WelcomeImage.Source = new BitmapImage(new Uri(welcomePath));
                WelcomeImage.Visibility = Visibility.Visible;
                FallbackWelcome.Visibility = Visibility.Collapsed;
            }
        }
        catch { }
        */
    }
}
