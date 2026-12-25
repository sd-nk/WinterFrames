using System.Windows;
using WinterFrames.App.ViewModels;

namespace WinterFrames.App.Views;

public partial class MainWindow : Window
{
    public MainWindow()
    {
        InitializeComponent();
        DataContext = new MainViewModel();
    }
}
