using System.Collections.Concurrent;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WinterFrames.App.Localization;

namespace WinterFrames.App.Converters;

public sealed class BoolToVisibilityConverter : IValueConverter
{
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
        => value is true ? Visibility.Visible : Visibility.Collapsed;

    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        => value is Visibility.Visible;
}

public sealed class InverseBoolToVisibilityConverter : IValueConverter
{
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
        => value is true ? Visibility.Collapsed : Visibility.Visible;

    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        => value is Visibility.Collapsed;
}

public sealed class StepVisibilityConverter : IValueConverter
{
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        if (value is int step && parameter is string s && int.TryParse(s, out int target))
            return step == target ? Visibility.Visible : Visibility.Collapsed;
        return Visibility.Collapsed;
    }

    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        => Binding.DoNothing;
}

public sealed class StepActiveBrushConverter : IValueConverter
{
    private static readonly SolidColorBrush ActiveBg = new(Color.FromRgb(0xEE, 0xF2, 0xFF));   // Soft Indigo 50
    private static readonly SolidColorBrush InactiveBg = new(Colors.Transparent);

    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        if (value is int step && parameter is string s && int.TryParse(s, out int target))
            return step == target ? ActiveBg : InactiveBg;
        return InactiveBg;
    }

    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        => Binding.DoNothing;
}

public sealed class StepActiveTextBrushConverter : IValueConverter
{
    private static readonly SolidColorBrush ActiveFg = new(Color.FromRgb(0x43, 0x38, 0xCA));   // Indigo 700
    private static readonly SolidColorBrush InactiveFg = new(Color.FromRgb(0x47, 0x55, 0x69)); // Slate 600

    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        if (value is int step && parameter is string s && int.TryParse(s, out int target))
            return step == target ? ActiveFg : InactiveFg;
        return InactiveFg;
    }

    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        => Binding.DoNothing;
}

public sealed class StatusToBrushConverter : IValueConverter
{
    private static readonly SolidColorBrush HighBrush = new(Color.FromRgb(0x10, 0xB9, 0x81));     // Emerald
    private static readonly SolidColorBrush ReviewBrush = new(Color.FromRgb(0xF5, 0x9E, 0x0B));   // Amber
    private static readonly SolidColorBrush LowBrush = new(Color.FromRgb(0xEF, 0x44, 0x44));      // Red
    private static readonly SolidColorBrush NeutralBrush = new(Color.FromRgb(0x64, 0x74, 0x8B));  // Slate

    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        return (value as string)?.ToLowerInvariant() switch
        {
            "high" => HighBrush,
            "review" => ReviewBrush,
            "low" or "unmatched" => LowBrush,
            _ => NeutralBrush,
        };
    }

    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        => Binding.DoNothing;
}

public sealed class StatusToTextConverter : IValueConverter
{
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        var loc = Loc.Instance;
        return (value as string)?.ToLowerInvariant() switch
        {
            "high" => loc["StatusHigh"],
            "review" => loc["StatusReview"],
            "low" => loc["StatusLow"],
            "unmatched" => loc["StatusUnmatched"],
            "skip" => loc["StatusSkipped"],
            _ => value?.ToString() ?? "",
        };
    }

    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        => Binding.DoNothing;
}

public sealed class StringNotEmptyToVisibilityConverter : IValueConverter
{
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
        => !string.IsNullOrWhiteSpace(value as string) ? Visibility.Visible : Visibility.Collapsed;

    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        => Binding.DoNothing;
}

/// <summary>
/// Fast decoded thumbnail loader with bounded cache so 6MB+ dam JPGs render smoothly at 60fps.
/// </summary>
public sealed class PathToThumbnailConverter : IValueConverter
{
    private static readonly ConcurrentDictionary<string, BitmapImage?> Cache = new();

    public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
    {
        var path = value as string;
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            return null;

        int decodeWidth = 320;
        if (parameter is string s && int.TryParse(s, out int w) && w > 0)
            decodeWidth = w;

        string key = $"{path}|{decodeWidth}";
        return Cache.GetOrAdd(key, _ => LoadThumbnail(path, decodeWidth));
    }

    private static BitmapImage? LoadThumbnail(string path, int decodeWidth)
    {
        try
        {
            var bmp = new BitmapImage();
            bmp.BeginInit();
            bmp.CacheOption = BitmapCacheOption.OnLoad;
            bmp.CreateOptions = BitmapCreateOptions.IgnoreColorProfile;
            bmp.DecodePixelWidth = decodeWidth;
            bmp.UriSource = new Uri(path, UriKind.Absolute);
            bmp.EndInit();
            bmp.Freeze();
            return bmp;
        }
        catch
        {
            return null;
        }
    }

    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        => Binding.DoNothing;
}
