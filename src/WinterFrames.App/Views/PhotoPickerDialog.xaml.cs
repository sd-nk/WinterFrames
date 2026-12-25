using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using WinterFrames.App.Models;

namespace WinterFrames.App.Views;

public partial class PhotoPickerDialog : Window
{
    public CandidateScore? SelectedCandidate { get; private set; }

    public PhotoPickerDialog(PhotoMatchItem targetSlot, List<CandidateScore> allCandidates)
    {
        InitializeComponent();

        TargetTitleText.Text = $"[{targetSlot.CategoryBadge}]  {targetSlot.OldFilename}";
        if (!string.IsNullOrWhiteSpace(targetSlot.OldPath) && File.Exists(targetSlot.OldPath))
        {
            try
            {
                var bmp = new BitmapImage();
                bmp.BeginInit();
                bmp.CacheOption = BitmapCacheOption.OnLoad;
                bmp.DecodePixelWidth = 300;
                bmp.UriSource = new Uri(targetSlot.OldPath, UriKind.Absolute);
                bmp.EndInit();
                bmp.Freeze();
                TargetPreviewImg.Source = bmp;
            }
            catch { }
        }

        PhotoListBox.ItemsSource = allCandidates;
        var current = allCandidates.FirstOrDefault(c =>
            string.Equals(c.NewPath, targetSlot.MatchedNewPath, StringComparison.OrdinalIgnoreCase));
        PhotoListBox.SelectedItem = current ?? allCandidates.FirstOrDefault();
    }

    private void Select_Click(object sender, RoutedEventArgs e)
    {
        SelectedCandidate = PhotoListBox.SelectedItem as CandidateScore;
        if (SelectedCandidate != null)
            DialogResult = true;
    }

    private void Cancel_Click(object sender, RoutedEventArgs e) => DialogResult = false;

    private void PhotoListBox_MouseDoubleClick(object sender, MouseButtonEventArgs e)
    {
        SelectedCandidate = PhotoListBox.SelectedItem as CandidateScore;
        if (SelectedCandidate != null)
            DialogResult = true;
    }
}
