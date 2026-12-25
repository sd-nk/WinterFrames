using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

namespace WinterFrames.App.Models;

public abstract class NotifyBase : INotifyPropertyChanged
{
    public event PropertyChangedEventHandler? PropertyChanged;

    protected bool SetProperty<T>(ref T field, T value, [CallerMemberName] string? prop = null)
    {
        if (EqualityComparer<T>.Default.Equals(field, value)) return false;
        field = value;
        OnPropertyChanged(prop);
        return true;
    }

    protected void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public sealed class EnvironmentInfo : NotifyBase
{
    private string _modelDir = "";
    private bool _hasWeights;
    private bool _cudaAvailable;
    private string _gpuName = "";
    private string _device = "cpu";
    private string _engine = "checking...";
    private string _note = "";
    private bool _pythonOk;
    private string _pythonPath = "";

    public string ModelDir { get => _modelDir; set => SetProperty(ref _modelDir, value); }
    public bool HasWeights { get => _hasWeights; set { SetProperty(ref _hasWeights, value); OnPropertyChanged(nameof(SummaryBadge)); } }
    public bool CudaAvailable { get => _cudaAvailable; set { SetProperty(ref _cudaAvailable, value); OnPropertyChanged(nameof(SummaryBadge)); } }
    public string GpuName { get => _gpuName; set { SetProperty(ref _gpuName, value); OnPropertyChanged(nameof(SummaryBadge)); } }
    public string Device { get => _device; set { SetProperty(ref _device, value); OnPropertyChanged(nameof(SummaryBadge)); } }
    public string Engine { get => _engine; set { SetProperty(ref _engine, value); OnPropertyChanged(nameof(SummaryBadge)); } }
    public string Note { get => _note; set { SetProperty(ref _note, value); OnPropertyChanged(nameof(SummaryBadge)); } }
    public bool PythonOk { get => _pythonOk; set { SetProperty(ref _pythonOk, value); OnPropertyChanged(nameof(SummaryBadge)); } }
    public string PythonPath { get => _pythonPath; set => SetProperty(ref _pythonPath, value); }

    public string SummaryBadge
    {
        get
        {
            if (!PythonOk) return "Python Not Found";
            if (!string.IsNullOrWhiteSpace(Note) && Note.Contains("No module named", StringComparison.OrdinalIgnoreCase))
                return "Python Packages Missing — Run setup_python.bat";
            var dev = CudaAvailable && !string.IsNullOrWhiteSpace(GpuName) ? $"GPU: {GpuName}" : Device.ToUpperInvariant();
            return HasWeights ? $"DINOv2-large-reg ({dev})" : $"Fallback Mode ({dev}) — Put model in models\\dinov2-large-reg";
        }
    }
}

public sealed class NewFolderOption
{
    public string Name { get; set; } = "";
    public string Path { get; set; } = "";
    public override string ToString() => Name;
}

public sealed class OldPhotoInfo
{
    public string Path { get; set; } = "";
    public string Filename { get; set; } = "";
    public string Category { get; set; } = "6-1";
    public int? PhotoNumber { get; set; }
    public string PhotoLabel { get; set; } = "";
    public string Caption { get; set; } = "";
}

public sealed class InspectionMetadata : NotifyBase
{
    private string _bureau = "";
    private string _office = "";
    private string _inspectionType = "定期点検";
    private string _inspectionMethod = "人力点検";
    private string _inspectionDate = DateTime.Today.ToString("yyyy-MM-dd");
    private string _startTime = "09:00";
    private string _endTime = "11:00";
    private string _inspectors = "";
    private string _oldDate = "";

    public string Bureau { get => _bureau; set => SetProperty(ref _bureau, value); }
    public string Office { get => _office; set => SetProperty(ref _office, value); }
    public string InspectionType { get => _inspectionType; set => SetProperty(ref _inspectionType, value); }
    public string InspectionMethod { get => _inspectionMethod; set => SetProperty(ref _inspectionMethod, value); }

    public string InspectionDate
    {
        get => _inspectionDate;
        set
        {
            if (SetProperty(ref _inspectionDate, value))
            {
                OnPropertyChanged(nameof(FormattedReiwaDate));
                OnPropertyChanged(nameof(FormattedShortJpDate));
            }
        }
    }

    public string StartTime
    {
        get => _startTime;
        set { if (SetProperty(ref _startTime, value)) OnPropertyChanged(nameof(FormattedTimeRange)); }
    }

    public string EndTime
    {
        get => _endTime;
        set { if (SetProperty(ref _endTime, value)) OnPropertyChanged(nameof(FormattedTimeRange)); }
    }

    public string Inspectors { get => _inspectors; set => SetProperty(ref _inspectors, value); }
    public string OldDate { get => _oldDate; set => SetProperty(ref _oldDate, value); }

    public string FormattedReiwaDate
    {
        get
        {
            var m = Regex.Match(_inspectionDate ?? "", @"^(\d{4})-(\d{1,2})-(\d{1,2})$");
            if (!m.Success) return _inspectionDate ?? "";
            int y = int.Parse(m.Groups[1].Value);
            int mo = int.Parse(m.Groups[2].Value);
            int d = int.Parse(m.Groups[3].Value);
            int reiwa = y - 2018;
            string era = reiwa >= 1 ? $"令和{reiwa}" : $"平成{y - 1988}";
            return $"{y}({era})年{mo}月{d}日";
        }
    }

    public string FormattedShortJpDate
    {
        get
        {
            var m = Regex.Match(_inspectionDate ?? "", @"^(\d{4})-(\d{1,2})-(\d{1,2})$");
            if (!m.Success) return _inspectionDate ?? "";
            int y = int.Parse(m.Groups[1].Value);
            int mo = int.Parse(m.Groups[2].Value);
            int d = int.Parse(m.Groups[3].Value);
            return $"{d:00}日{mo:02d}月{y % 100:02d}年";
        }
    }

    public string FormattedTimeRange
    {
        get
        {
            static string Fmt(string t)
            {
                var m = Regex.Match(t ?? "", @"^(\d{1,2}):(\d{1,2})$");
                return m.Success ? $"{int.Parse(m.Groups[1].Value)}時{int.Parse(m.Groups[2].Value):00}分" : (t ?? "");
            }
            return $"{Fmt(_startTime)} ～ {Fmt(_endTime)}";
        }
    }
}

public sealed class CandidateScore : NotifyBase
{
    public string NewPath { get; set; } = "";
    public string NewFilename { get; set; } = "";
    public double Score { get; set; }
    public bool IsAlreadyAssigned { get; set; }
    public string ScorePercent => $"{Score * 100:0.0}%";
}

public sealed class PhotoMatchItem : NotifyBase
{
    private string _matchedNewPath = "";
    private string _matchedNewFilename = "";
    private double _score;
    private string _status = "unmatched";
    private string _action = "replace";

    public string OldPath { get; set; } = "";
    public string OldFilename { get; set; } = "";
    public string Category { get; set; } = "6-1";
    public int? PhotoNumber { get; set; }
    public string PhotoLabel { get; set; } = "";
    public string Caption { get; set; } = "";

    public string MatchedNewPath
    {
        get => _matchedNewPath;
        set { if (SetProperty(ref _matchedNewPath, value)) OnPropertyChanged(nameof(HasMatchedPhoto)); }
    }

    public string MatchedNewFilename
    {
        get => _matchedNewFilename;
        set => SetProperty(ref _matchedNewFilename, value);
    }

    public double Score
    {
        get => _score;
        set { if (SetProperty(ref _score, value)) OnPropertyChanged(nameof(ScorePercent)); }
    }

    public string Status
    {
        get => _status;
        set { if (SetProperty(ref _status, value)) OnPropertyChanged(nameof(NeedsAttention)); }
    }

    public string Action
    {
        get => _action;
        set { if (SetProperty(ref _action, value)) OnPropertyChanged(nameof(IsSkipped)); }
    }

    public ObservableCollection<CandidateScore> Candidates { get; } = new();

    public string ScorePercent => $"{Score * 100:0.0}%";
    public bool HasMatchedPhoto => !string.IsNullOrWhiteSpace(MatchedNewPath) && Action != "skip";
    public bool IsSkipped => Action == "skip";
    public bool NeedsAttention => Status is "review" or "low" or "unmatched";
    public string CategoryBadge => Category == "6-1" ? "様式6-1" : "様式6-2";
}

public sealed class FacilityItem : NotifyBase
{
    private bool _selected;
    private string _newFolderName = "";
    private string _newFolderPath = "";
    private int _newPhotoCount;
    private double _pairConfidence;

    public string Id { get; set; } = "";
    public string OldFolderName { get; set; } = "";
    public string OldFolderPath { get; set; } = "";
    public string YearFolderName { get; set; } = "";
    public string YearFolderPath { get; set; } = "";
    public string ExcelPath { get; set; } = "";
    public string ExcelName { get; set; } = "";
    public string PhotoRootPath { get; set; } = "";
    public string Form61Dir { get; set; } = "";
    public string Form62Dir { get; set; } = "";

    public List<OldPhotoInfo> OldPhotos61 { get; set; } = new();
    public List<OldPhotoInfo> OldPhotos62 { get; set; } = new();
    public int OldPhotoCount => OldPhotos61.Count + OldPhotos62.Count;

    public List<string> NewPhotos { get; set; } = new();

    public bool Selected { get => _selected; set => SetProperty(ref _selected, value); }
    public string NewFolderName { get => _newFolderName; set => SetProperty(ref _newFolderName, value); }
    public string NewFolderPath { get => _newFolderPath; set => SetProperty(ref _newFolderPath, value); }
    public int NewPhotoCount { get => _newPhotoCount; set => SetProperty(ref _newPhotoCount, value); }
    public double PairConfidence { get => _pairConfidence; set => SetProperty(ref _pairConfidence, value); }

    public string ExifDateIso { get; set; } = "";
    public string ExifStartTime { get; set; } = "";
    public string ExifEndTime { get; set; } = "";

    public InspectionMetadata Metadata { get; } = new();
    public ObservableCollection<PhotoMatchItem> Matches { get; } = new();

    public int NeedsReviewCount => Matches.Count(m => m.NeedsAttention);
}

public sealed class LogEntry
{
    public string Timestamp { get; set; } = DateTime.Now.ToString("HH:mm:ss");
    public string Level { get; set; } = "info";
    public string Message { get; set; } = "";
}
