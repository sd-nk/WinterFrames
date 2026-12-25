using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Data;
using Microsoft.Win32;
using WinterFrames.App.Localization;
using WinterFrames.App.Models;
using WinterFrames.App.Services;
using WinterFrames.App.Views;

namespace WinterFrames.App.ViewModels;

public sealed class MainViewModel : ViewModelBase
{
    private readonly PythonBridgeService _python = new();

    private int _currentStep;
    private bool _isBusy;
    private int _progressPercent;
    private string _progressMessage = "";
    private string _oldRootFolder = "";
    private string _newRootFolder = "";
    private string _outputRootFolder = "";
    private bool _includeSubfoldersNew;
    private bool _excludePatrol = false;
    private double _highThreshold = 0.65;
    private double _lowThreshold = 0.45;
    private string _selectedExcelEngine = "auto";
    private string _reviewFilter = "all";
    private string _generationSummaryText = "";
    private bool _hasGeneratedOutput;
    private string _logText = "";

    private FacilityItem? _selectedMetadataFacility;
    private FacilityItem? _selectedReviewFacility;
    private PhotoMatchItem? _selectedMatchItem;

    public EnvironmentInfo EnvInfo { get; } = new();
    public ObservableCollection<FacilityItem> Facilities { get; } = new();
    public ObservableCollection<NewFolderOption> AvailableNewFolders { get; } = new();
    public ObservableCollection<LogEntry> Logs { get; } = new();

    public ICollectionView SelectedFacilitiesView { get; }

    public int CurrentStep
    {
        get => _currentStep;
        set => SetProperty(ref _currentStep, Math.Clamp(value, 0, 4));
    }

    public bool IsBusy
    {
        get => _isBusy;
        set => SetProperty(ref _isBusy, value);
    }

    public int ProgressPercent
    {
        get => _progressPercent;
        set => SetProperty(ref _progressPercent, value);
    }

    public string ProgressMessage
    {
        get => _progressMessage;
        set => SetProperty(ref _progressMessage, value);
    }

    public string OldRootFolder
    {
        get => _oldRootFolder;
        set
        {
            if (SetProperty(ref _oldRootFolder, value) && string.IsNullOrWhiteSpace(OutputRootFolder) && !string.IsNullOrWhiteSpace(value))
            {
                var parent = Path.GetDirectoryName(value.TrimEnd('\\', '/')) ?? value;
                OutputRootFolder = Path.Combine(parent, $"Generated_Report_{DateTime.Now:yyyyMMdd_HHmm}");
            }
        }
    }

    public string NewRootFolder { get => _newRootFolder; set => SetProperty(ref _newRootFolder, value); }
    public string OutputRootFolder { get => _outputRootFolder; set => SetProperty(ref _outputRootFolder, value); }
    public bool IncludeSubfoldersNew { get => _includeSubfoldersNew; set => SetProperty(ref _includeSubfoldersNew, value); }
    public bool ExcludePatrol { get => _excludePatrol; set => SetProperty(ref _excludePatrol, value); }
    public double HighThreshold { get => _highThreshold; set => SetProperty(ref _highThreshold, value); }
    public double LowThreshold { get => _lowThreshold; set => SetProperty(ref _lowThreshold, value); }
    public string SelectedExcelEngine { get => _selectedExcelEngine; set => SetProperty(ref _selectedExcelEngine, value); }
    public string GenerationSummaryText { get => _generationSummaryText; set => SetProperty(ref _generationSummaryText, value); }
    public bool HasGeneratedOutput { get => _hasGeneratedOutput; set => SetProperty(ref _hasGeneratedOutput, value); }
    public string LogText { get => _logText; set => SetProperty(ref _logText, value); }

    public FacilityItem? SelectedMetadataFacility
    {
        get => _selectedMetadataFacility;
        set => SetProperty(ref _selectedMetadataFacility, value);
    }

    public FacilityItem? SelectedReviewFacility
    {
        get => _selectedReviewFacility;
        set
        {
            if (SetProperty(ref _selectedReviewFacility, value))
            {
                RefreshFilteredMatches();
                SelectedMatchItem = FilteredMatches.FirstOrDefault();
            }
        }
    }

    public PhotoMatchItem? SelectedMatchItem
    {
        get => _selectedMatchItem;
        set => SetProperty(ref _selectedMatchItem, value);
    }

    public string ReviewFilter
    {
        get => _reviewFilter;
        set
        {
            if (SetProperty(ref _reviewFilter, value))
                RefreshFilteredMatches();
        }
    }

    public ObservableCollection<PhotoMatchItem> FilteredMatches { get; } = new();

    // Commands
    public RelayCommand ToggleLanguageCommand { get; }
    public RelayCommand GoToStepCommand { get; }
    public RelayCommand NextStepCommand { get; }
    public RelayCommand PrevStepCommand { get; }
    public RelayCommand BrowseOldFolderCommand { get; }
    public RelayCommand BrowseNewFolderCommand { get; }
    public RelayCommand BrowseOutputFolderCommand { get; }
    public AsyncRelayCommand CheckEnvCommand { get; }
    public AsyncRelayCommand ScanFoldersCommand { get; }
    public RelayCommand SelectAllFacilitiesCommand { get; }
    public RelayCommand ClearAllFacilitiesCommand { get; }
    public RelayCommand ChangeFacilityPairCommand { get; }
    public RelayCommand UseExifDateTimeCommand { get; }
    public RelayCommand ApplyMetadataToAllCommand { get; }
    public AsyncRelayCommand RunMatchingCommand { get; }
    public RelayCommand SetReviewFilterCommand { get; }
    public RelayCommand AssignCandidateCommand { get; }
    public RelayCommand BrowseAllNewPhotosCommand { get; }
    public RelayCommand ToggleSkipMatchCommand { get; }
    public AsyncRelayCommand RunGenerateCommand { get; }
    public RelayCommand OpenOutputFolderCommand { get; }
    public RelayCommand CopyLogsCommand { get; }

    public MainViewModel()
    {
        SelectedFacilitiesView = CollectionViewSource.GetDefaultView(Facilities);

        ToggleLanguageCommand = new RelayCommand(() => Loc.Instance.ToggleLanguage());
        GoToStepCommand = new RelayCommand(p =>
        {
            if (p is string s && int.TryParse(s, out int idx))
                CurrentStep = idx;
        });
        NextStepCommand = new RelayCommand(() =>
        {
            if (CurrentStep < 4) CurrentStep++;
            SyncActiveFacilitySelections();
        });
        PrevStepCommand = new RelayCommand(() =>
        {
            if (CurrentStep > 0) CurrentStep--;
        });

        BrowseOldFolderCommand = new RelayCommand(() =>
        {
            var path = PickFolder(OldRootFolder);
            if (!string.IsNullOrWhiteSpace(path)) OldRootFolder = path;
        });
        BrowseNewFolderCommand = new RelayCommand(() =>
        {
            var path = PickFolder(NewRootFolder);
            if (!string.IsNullOrWhiteSpace(path)) NewRootFolder = path;
        });
        BrowseOutputFolderCommand = new RelayCommand(() =>
        {
            var path = PickFolder(OutputRootFolder);
            if (!string.IsNullOrWhiteSpace(path)) OutputRootFolder = path;
        });

        CheckEnvCommand = new AsyncRelayCommand(CheckEnvironmentAsync);
        ScanFoldersCommand = new AsyncRelayCommand(ScanFoldersAsync, () => !IsBusy);

        SelectAllFacilitiesCommand = new RelayCommand(() =>
        {
            foreach (var f in Facilities) f.Selected = true;
        });
        ClearAllFacilitiesCommand = new RelayCommand(() =>
        {
            foreach (var f in Facilities) f.Selected = false;
        });
        ChangeFacilityPairCommand = new RelayCommand(p =>
        {
            if (p is FacilityItem fac) ChangeFacilityNewFolder(fac);
        });

        UseExifDateTimeCommand = new RelayCommand(ApplyExifToCurrentFacility);
        ApplyMetadataToAllCommand = new RelayCommand(ApplyMetadataToAllSelected);

        RunMatchingCommand = new AsyncRelayCommand(RunMatchingAsync, () => !IsBusy);
        SetReviewFilterCommand = new RelayCommand(p =>
        {
            if (p is string filter) ReviewFilter = filter;
        });
        AssignCandidateCommand = new RelayCommand(p =>
        {
            if (p is CandidateScore cand && SelectedMatchItem != null)
                AssignNewPhotoToMatch(SelectedMatchItem, cand.NewPath, cand.Score);
        });
        BrowseAllNewPhotosCommand = new RelayCommand(OpenPhotoPickerDialog);
        ToggleSkipMatchCommand = new RelayCommand(() =>
        {
            if (SelectedMatchItem == null) return;
            SelectedMatchItem.Action = SelectedMatchItem.IsSkipped ? "replace" : "skip";
            if (SelectedMatchItem.IsSkipped) SelectedMatchItem.Status = "skip";
            else SelectedMatchItem.Status = ClassifyScore(SelectedMatchItem.Score);
        });

        RunGenerateCommand = new AsyncRelayCommand(RunGenerationAsync, () => !IsBusy);
        OpenOutputFolderCommand = new RelayCommand(() =>
        {
            if (!string.IsNullOrWhiteSpace(OutputRootFolder) && Directory.Exists(OutputRootFolder))
            {
                Process.Start(new ProcessStartInfo
                {
                    FileName = OutputRootFolder,
                    UseShellExecute = true,
                });
            }
        });
        CopyLogsCommand = new RelayCommand(() =>
        {
            try
            {
                if (!string.IsNullOrEmpty(LogText))
                    Clipboard.SetText(LogText);
            }
            catch { }
        });

        // Fire initial hardware / model check
        _ = CheckEnvironmentAsync();
    }

    private void AddLog(string level, string message)
    {
        Application.Current?.Dispatcher.BeginInvoke(() =>
        {
            var entry = new LogEntry { Level = level, Message = message };
            Logs.Add(entry);
            if (Logs.Count > 500) Logs.RemoveAt(0);
            LogText = string.Join(Environment.NewLine, Logs.Select(l => $"[{l.Timestamp}] {l.Message}"));
        });
    }

    private static string? PickFolder(string initialDir)
    {
        var dlg = new OpenFolderDialog
        {
            InitialDirectory = Directory.Exists(initialDir) ? initialDir : "",
            Multiselect = false,
        };
        return dlg.ShowDialog() == true ? dlg.FolderName : null;
    }

    private void SyncActiveFacilitySelections()
    {
        var firstSel = Facilities.FirstOrDefault(f => f.Selected) ?? Facilities.FirstOrDefault();
        if (SelectedMetadataFacility == null || !Facilities.Contains(SelectedMetadataFacility))
            SelectedMetadataFacility = firstSel;
        if (SelectedReviewFacility == null || !Facilities.Contains(SelectedReviewFacility))
            SelectedReviewFacility = firstSel;
    }

    public async Task CheckEnvironmentAsync()
    {
        try
        {
            _python.ClearPythonCache();
            var py = await _python.FindPythonExecutableAsync();
            EnvInfo.PythonPath = py ?? "";
            EnvInfo.PythonOk = py != null;
            EnvInfo.ModelDir = _python.DefaultModelDir;
            if (py == null)
            {
                EnvInfo.Engine = "Python not found";
                return;
            }

            var data = await _python.RunCommandAsync(
                "check-env",
                null,
                extraArgs: $"--model-dir \"{_python.DefaultModelDir}\"");

            EnvInfo.HasWeights = data.GetProperty("has_weights").GetBoolean();
            EnvInfo.CudaAvailable = data.GetProperty("cuda_available").GetBoolean();
            EnvInfo.GpuName = data.GetProperty("gpu_name").GetString() ?? "";
            EnvInfo.Device = data.GetProperty("device").GetString() ?? "cpu";
            EnvInfo.Engine = data.GetProperty("engine").GetString() ?? "fallback";
            EnvInfo.Note = data.GetProperty("note").GetString() ?? "";
            AddLog("info", $"Environment ready: {EnvInfo.SummaryBadge}");
        }
        catch (Exception ex)
        {
            EnvInfo.Note = ex.Message;
            AddLog("error", $"Environment check failed: {ex.Message}");
        }
    }

    private async Task ScanFoldersAsync()
    {
        if (string.IsNullOrWhiteSpace(OldRootFolder) || string.IsNullOrWhiteSpace(NewRootFolder))
        {
            MessageBox.Show(
                Loc.Instance.IsJapanese
                    ? "前年度フォルダと今年度写真フォルダの両方を選択してください。"
                    : "Please select both the Last Year folder and the New Year Photos folder.",
                "WinterFrames",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            return;
        }

        IsBusy = true;
        ProgressPercent = 5;
        ProgressMessage = Loc.Instance.IsJapanese ? "フォルダをスキャンしています..." : "Scanning folders...";
        try
        {
            var req = new
            {
                old_root = OldRootFolder,
                new_root = NewRootFolder,
                include_subfolders_new = IncludeSubfoldersNew,
                exclude_patrol = ExcludePatrol,
            };

            var data = await _python.RunCommandAsync(
                "scan",
                req,
                onProgress: (pct, msg) => Application.Current.Dispatcher.BeginInvoke(() =>
                {
                    ProgressPercent = pct;
                    ProgressMessage = msg;
                }),
                onLog: AddLog);

            Facilities.Clear();
            AvailableNewFolders.Clear();

            if (data.TryGetProperty("available_new_folders", out var newFolds))
            {
                foreach (var nf in newFolds.EnumerateArray())
                {
                    AvailableNewFolders.Add(new NewFolderOption
                    {
                        Name = nf.GetProperty("name").GetString() ?? "",
                        Path = nf.GetProperty("path").GetString() ?? "",
                    });
                }
            }

            foreach (var f in data.GetProperty("facilities").EnumerateArray())
            {
                var item = new FacilityItem
                {
                    Id = f.GetProperty("id").GetString() ?? "",
                    OldFolderName = f.GetProperty("old_folder_name").GetString() ?? "",
                    OldFolderPath = f.GetProperty("old_folder_path").GetString() ?? "",
                    YearFolderName = f.GetProperty("year_folder_name").GetString() ?? "",
                    YearFolderPath = f.GetProperty("year_folder_path").GetString() ?? "",
                    ExcelPath = f.GetProperty("excel_path").GetString() ?? "",
                    ExcelName = f.GetProperty("excel_name").GetString() ?? "",
                    PhotoRootPath = f.GetProperty("photo_root_path").GetString() ?? "",
                    Form61Dir = f.GetProperty("form6_1_dir").GetString() ?? "",
                    Form62Dir = f.GetProperty("form6_2_dir").GetString() ?? "",
                    NewFolderName = f.GetProperty("new_folder_name").GetString() ?? "",
                    NewFolderPath = f.GetProperty("new_folder_path").GetString() ?? "",
                    NewPhotoCount = f.GetProperty("new_photo_count").GetInt32(),
                    PairConfidence = f.GetProperty("pair_confidence").GetDouble(),
                    Selected = f.GetProperty("selected").GetBoolean(),
                };

                foreach (var p in f.GetProperty("old_photos_6_1").EnumerateArray())
                    item.OldPhotos61.Add(ParseOldPhoto(p));
                foreach (var p in f.GetProperty("old_photos_6_2").EnumerateArray())
                    item.OldPhotos62.Add(ParseOldPhoto(p));
                foreach (var np in f.GetProperty("new_photos").EnumerateArray())
                {
                    var s = np.GetString();
                    if (!string.IsNullOrEmpty(s)) item.NewPhotos.Add(s);
                }

                var exif = f.GetProperty("exif_suggested");
                item.ExifDateIso = exif.GetProperty("date_iso").GetString() ?? "";
                item.ExifStartTime = exif.GetProperty("start_time").GetString() ?? "";
                item.ExifEndTime = exif.GetProperty("end_time").GetString() ?? "";

                var meta = f.GetProperty("excel_metadata");
                item.Metadata.Bureau = meta.GetProperty("bureau").GetString() ?? "";
                item.Metadata.Office = meta.GetProperty("office").GetString() ?? "";
                item.Metadata.InspectionType = meta.GetProperty("inspection_type").GetString() ?? "定期点検";
                item.Metadata.InspectionMethod = meta.GetProperty("inspection_method").GetString() ?? "人力点検";
                item.Metadata.OldDate = meta.GetProperty("old_date").GetString() ?? "";
                item.Metadata.Inspectors = meta.GetProperty("inspectors").GetString() ?? "";

                // Auto-suggest date/time from new photo EXIF if available!
                if (!string.IsNullOrWhiteSpace(item.ExifDateIso))
                    item.Metadata.InspectionDate = item.ExifDateIso;
                if (!string.IsNullOrWhiteSpace(item.ExifStartTime))
                    item.Metadata.StartTime = item.ExifStartTime;
                if (!string.IsNullOrWhiteSpace(item.ExifEndTime))
                    item.Metadata.EndTime = item.ExifEndTime;

                Facilities.Add(item);
            }

            SyncActiveFacilitySelections();
            AddLog("info", $"Scanned {Facilities.Count} facilities ({Facilities.Count(x => x.Selected)} ready).");
        }
        catch (Exception ex)
        {
            AddLog("error", ex.Message);
            MessageBox.Show(ex.Message, "Scan Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            IsBusy = false;
        }
    }

    private static OldPhotoInfo ParseOldPhoto(JsonElement p) => new()
    {
        Path = p.GetProperty("path").GetString() ?? "",
        Filename = p.GetProperty("filename").GetString() ?? "",
        Category = p.GetProperty("category").GetString() ?? "6-1",
        PhotoNumber = p.GetProperty("photo_number").ValueKind == JsonValueKind.Number
            ? p.GetProperty("photo_number").GetInt32()
            : null,
        PhotoLabel = p.GetProperty("photo_label").GetString() ?? "",
        Caption = p.GetProperty("caption").GetString() ?? "",
    };

    private void ChangeFacilityNewFolder(FacilityItem fac)
    {
        var picked = PickFolder(string.IsNullOrWhiteSpace(fac.NewFolderPath) ? NewRootFolder : fac.NewFolderPath);
        if (string.IsNullOrWhiteSpace(picked) || !Directory.Exists(picked)) return;

        fac.NewFolderPath = picked;
        fac.NewFolderName = Path.GetFileName(picked.TrimEnd('\\', '/'));

        var exts = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff" };
        var searchOpt = IncludeSubfoldersNew ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        var imgs = Directory.EnumerateFiles(picked, "*.*", searchOpt)
            .Where(f => exts.Contains(Path.GetExtension(f)) && (!ExcludePatrol || !f.Contains("巡視")))
            .OrderBy(f => f)
            .ToList();

        fac.NewPhotos = imgs;
        fac.NewPhotoCount = imgs.Count;
        if (imgs.Count > 0 && !string.IsNullOrWhiteSpace(fac.ExcelPath))
            fac.Selected = true;
    }

    private void ApplyExifToCurrentFacility()
    {
        var f = SelectedMetadataFacility;
        if (f == null) return;
        if (!string.IsNullOrWhiteSpace(f.ExifDateIso)) f.Metadata.InspectionDate = f.ExifDateIso;
        if (!string.IsNullOrWhiteSpace(f.ExifStartTime)) f.Metadata.StartTime = f.ExifStartTime;
        if (!string.IsNullOrWhiteSpace(f.ExifEndTime)) f.Metadata.EndTime = f.ExifEndTime;
    }

    private void ApplyMetadataToAllSelected()
    {
        var src = SelectedMetadataFacility;
        if (src == null) return;
        foreach (var f in Facilities.Where(x => x.Selected))
        {
            f.Metadata.InspectionDate = src.Metadata.InspectionDate;
            f.Metadata.StartTime = src.Metadata.StartTime;
            f.Metadata.EndTime = src.Metadata.EndTime;
            f.Metadata.Inspectors = src.Metadata.Inspectors;
            f.Metadata.InspectionType = src.Metadata.InspectionType;
            f.Metadata.InspectionMethod = src.Metadata.InspectionMethod;
        }
        AddLog("info", "Applied inspection date, time, and inspectors to all selected facilities.");
    }

    private async Task RunMatchingAsync()
    {
        var selected = Facilities.Where(f => f.Selected).ToList();
        if (selected.Count == 0)
        {
            MessageBox.Show(
                Loc.Instance.IsJapanese ? "対象施設が選択されていません。" : "No facilities are selected.",
                "WinterFrames",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            return;
        }

        IsBusy = true;
        ProgressPercent = 1;
        ProgressMessage = Loc.Instance.IsJapanese ? "AIモデルを読み込んでいます..." : "Loading AI model...";

        try
        {
            var req = new
            {
                model_dir = _python.DefaultModelDir,
                high_threshold = HighThreshold,
                low_threshold = LowThreshold,
                facilities = selected.Select(f => new
                {
                    id = f.Id,
                    old_folder_name = f.OldFolderName,
                    old_photos_6_1 = f.OldPhotos61.Select(p => new
                    {
                        path = p.Path,
                        filename = p.Filename,
                        category = p.Category,
                        photo_number = p.PhotoNumber,
                        photo_label = p.PhotoLabel,
                        caption = p.Caption,
                    }),
                    old_photos_6_2 = f.OldPhotos62.Select(p => new
                    {
                        path = p.Path,
                        filename = p.Filename,
                        category = p.Category,
                        photo_number = p.PhotoNumber,
                        photo_label = p.PhotoLabel,
                        caption = p.Caption,
                    }),
                    new_photos = f.NewPhotos,
                }),
            };

            var data = await _python.RunCommandAsync(
                "match",
                req,
                onProgress: (pct, msg) => Application.Current.Dispatcher.BeginInvoke(() =>
                {
                    ProgressPercent = pct;
                    ProgressMessage = msg;
                }),
                onLog: AddLog);

            var facMap = selected.ToDictionary(f => f.Id);
            foreach (var fRes in data.GetProperty("facilities").EnumerateArray())
            {
                var id = fRes.GetProperty("id").GetString() ?? "";
                if (!facMap.TryGetValue(id, out var fac)) continue;

                fac.Matches.Clear();
                foreach (var m in fRes.GetProperty("matches").EnumerateArray())
                {
                    var mi = new PhotoMatchItem
                    {
                        OldPath = m.GetProperty("old_path").GetString() ?? "",
                        OldFilename = m.GetProperty("old_filename").GetString() ?? "",
                        Category = m.GetProperty("category").GetString() ?? "6-1",
                        PhotoNumber = m.GetProperty("photo_number").ValueKind == JsonValueKind.Number
                            ? m.GetProperty("photo_number").GetInt32()
                            : null,
                        PhotoLabel = m.GetProperty("photo_label").GetString() ?? "",
                        Caption = m.GetProperty("caption").GetString() ?? "",
                        MatchedNewPath = m.GetProperty("matched_new_path").GetString() ?? "",
                        MatchedNewFilename = m.GetProperty("matched_new_filename").GetString() ?? "",
                        Score = m.GetProperty("score").GetDouble(),
                        Status = m.GetProperty("status").GetString() ?? "unmatched",
                        Action = m.GetProperty("action").GetString() ?? "replace",
                    };

                    foreach (var c in m.GetProperty("candidates").EnumerateArray())
                    {
                        mi.Candidates.Add(new CandidateScore
                        {
                            NewPath = c.GetProperty("new_path").GetString() ?? "",
                            NewFilename = c.GetProperty("new_filename").GetString() ?? "",
                            Score = c.GetProperty("score").GetDouble(),
                        });
                    }
                    fac.Matches.Add(mi);
                }
            }

            SelectedReviewFacility = selected.FirstOrDefault();
            RefreshFilteredMatches();
            SelectedMatchItem = FilteredMatches.FirstOrDefault();
            CurrentStep = 3; // Jump straight to Visual Review!
        }
        catch (Exception ex)
        {
            AddLog("error", ex.Message);
            MessageBox.Show(ex.Message, "AI Matching Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            IsBusy = false;
        }
    }

    private void RefreshFilteredMatches()
    {
        FilteredMatches.Clear();
        if (SelectedReviewFacility == null) return;

        IEnumerable<PhotoMatchItem> items = SelectedReviewFacility.Matches;
        items = ReviewFilter switch
        {
            "review" => items.Where(m => m.NeedsAttention || m.IsSkipped),
            "6-1" => items.Where(m => m.Category == "6-1"),
            "6-2" => items.Where(m => m.Category == "6-2"),
            _ => items,
        };

        foreach (var it in items)
            FilteredMatches.Add(it);
    }

    private string ClassifyScore(double score)
    {
        if (score >= HighThreshold) return "high";
        if (score >= LowThreshold) return "review";
        return "low";
    }

    private void AssignNewPhotoToMatch(PhotoMatchItem item, string newPath, double? score = null)
    {
        item.MatchedNewPath = newPath;
        item.MatchedNewFilename = Path.GetFileName(newPath);
        item.Action = "replace";
        if (score.HasValue)
            item.Score = score.Value;
        item.Status = "high"; // User explicitly verified/assigned!
        AddLog("info", $"Assigned {item.MatchedNewFilename} -> [{item.CategoryBadge}] {item.OldFilename}");
    }

    private void OpenPhotoPickerDialog()
    {
        if (SelectedReviewFacility == null || SelectedMatchItem == null) return;

        // Build complete sorted list of ALL new photos in this facility
        var scoreByPath = SelectedMatchItem.Candidates
            .GroupBy(c => c.NewPath)
            .ToDictionary(g => g.Key, g => g.First().Score);

        var assignedSet = SelectedReviewFacility.Matches
            .Where(m => !m.IsSkipped && !string.IsNullOrWhiteSpace(m.MatchedNewPath))
            .Select(m => m.MatchedNewPath)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var allOptions = SelectedReviewFacility.NewPhotos
            .Select(p => new CandidateScore
            {
                NewPath = p,
                NewFilename = Path.GetFileName(p),
                Score = scoreByPath.TryGetValue(p, out var sc) ? sc : 0.0,
                IsAlreadyAssigned = assignedSet.Contains(p),
            })
            .OrderByDescending(c => c.Score)
            .ToList();

        var dlg = new PhotoPickerDialog(SelectedMatchItem, allOptions)
        {
            Owner = Application.Current.MainWindow,
        };
        if (dlg.ShowDialog() == true && dlg.SelectedCandidate != null)
        {
            AssignNewPhotoToMatch(SelectedMatchItem, dlg.SelectedCandidate.NewPath, dlg.SelectedCandidate.Score);
        }
    }

    private async Task RunGenerationAsync()
    {
        var selected = Facilities.Where(f => f.Selected).ToList();
        if (selected.Count == 0)
        {
            MessageBox.Show(
                Loc.Instance.IsJapanese ? "出力対象の施設がありません。" : "No selected facilities to generate.",
                "WinterFrames",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            return;
        }
        if (string.IsNullOrWhiteSpace(OutputRootFolder))
        {
            MessageBox.Show(
                Loc.Instance.IsJapanese ? "出力（生成）フォルダを指定してください。" : "Please specify a Generated Output folder.",
                "WinterFrames",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            return;
        }

        IsBusy = true;
        HasGeneratedOutput = false;
        ProgressPercent = 2;
        ProgressMessage = Loc.Instance.IsJapanese ? "フォルダ生成とExcel更新を開始します..." : "Starting folder generation & Excel updates...";

        try
        {
            var req = new
            {
                output_root = OutputRootFolder,
                excel_engine = SelectedExcelEngine,
                facilities = selected.Select(f => new
                {
                    old_folder_name = f.OldFolderName,
                    old_folder_path = f.OldFolderPath,
                    excel_path = f.ExcelPath,
                    form6_1_dir = f.Form61Dir,
                    form6_2_dir = f.Form62Dir,
                    metadata = new
                    {
                        bureau = f.Metadata.Bureau,
                        office = f.Metadata.Office,
                        inspection_type = f.Metadata.InspectionType,
                        inspection_method = f.Metadata.InspectionMethod,
                        inspection_date = f.Metadata.InspectionDate,
                        start_time = f.Metadata.StartTime,
                        end_time = f.Metadata.EndTime,
                        inspectors = f.Metadata.Inspectors,
                    },
                    matches = f.Matches.Select(m => new
                    {
                        old_path = m.OldPath,
                        old_filename = m.OldFilename,
                        category = m.Category,
                        photo_number = m.PhotoNumber,
                        photo_label = m.PhotoLabel,
                        matched_new_path = m.MatchedNewPath,
                        action = m.Action,
                    }),
                }),
            };

            var data = await _python.RunCommandAsync(
                "generate",
                req,
                onProgress: (pct, msg) => Application.Current.Dispatcher.Invoke(() =>
                {
                    ProgressPercent = pct;
                    ProgressMessage = msg;
                }),
                onLog: AddLog);

            var lines = new List<string>();
            int errorCount = 0;
            foreach (var s in data.GetProperty("summaries").EnumerateArray())
            {
                var facName = s.GetProperty("facility").GetString();
                var copied = s.GetProperty("copied_photos").GetInt32();
                var exStats = s.GetProperty("excel_stats");
                var pasted = exStats.GetProperty("photos_pasted").GetInt32();
                var eng = exStats.GetProperty("engine").GetString() ?? "";
                bool hasError = eng.StartsWith("ERROR:", StringComparison.OrdinalIgnoreCase)
                                || (exStats.TryGetProperty("error", out var errProp) && !string.IsNullOrWhiteSpace(errProp.GetString()));
                if (hasError)
                {
                    errorCount++;
                    lines.Add($"✗ {facName} — {copied} photos copied, {pasted} Excel photos updated ({eng})");
                }
                else
                {
                    lines.Add($"✓ {facName} — {copied} photos copied, {pasted} Excel photos updated ({eng})");
                }
            }

            GenerationSummaryText = string.Join(Environment.NewLine, lines);
            HasGeneratedOutput = true;
            if (errorCount > 0)
                AddLog("error", $"Generation finished with {errorCount} error(s). Check log above. Output folder: {OutputRootFolder}");
            else
                AddLog("info", $"Generation complete! Output saved to: {OutputRootFolder}");
        }
        catch (Exception ex)
        {
            AddLog("error", ex.Message);
            MessageBox.Show(ex.Message, "Generation Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            IsBusy = false;
        }
    }
}
