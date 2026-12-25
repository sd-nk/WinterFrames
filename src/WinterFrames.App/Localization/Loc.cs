using System.ComponentModel;

namespace WinterFrames.App.Localization;

public sealed class Loc : INotifyPropertyChanged
{
    public static Loc Instance { get; } = new();

    private string _language = "JA"; // Default Japanese/English toggleable live

    public event PropertyChangedEventHandler? PropertyChanged;

    public string Language
    {
        get => _language;
        set
        {
            if (_language == value) return;
            _language = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Language)));
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsJapanese)));
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsEnglish)));
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs("Item[]"));
        }
    }

    public bool IsJapanese => _language == "JA";
    public bool IsEnglish => _language == "EN";

    public void ToggleLanguage() => Language = IsJapanese ? "EN" : "JA";

    public string this[string key]
    {
        get
        {
            var dict = IsJapanese ? Ja : En;
            if (dict.TryGetValue(key, out var val)) return val;
            if (En.TryGetValue(key, out var fallback)) return fallback;
            return key;
        }
    }

    private static readonly Dictionary<string, string> En = new()
    {
        ["AppTitle"] = "WinterFrames",
        ["AppSubtitle"] = "Sabo Dam Inspection Report & AI Photo Automator",
        ["LangToggle"] = "日本語",
        ["Step1Title"] = "1. Folders & Pairing",
        ["Step2Title"] = "2. Inspection Info",
        ["Step3Title"] = "3. AI Photo Match",
        ["Step4Title"] = "4. Visual Review",
        ["Step5Title"] = "5. Generate & Excel",

        ["Step1Header"] = "Select Last Year & New Year Folders",
        ["Step1Desc"] = "Original folders are NEVER modified. All outputs are written to a clean Generated folder.",
        ["OldFolderLabel"] = "Last Year Folder (Contains dam folders with R07, .xlsm, 点検写真)",
        ["NewFolderLabel"] = "New Year Photos Folder (Contains new dam photo folders)",
        ["OutFolderLabel"] = "Generated Output Folder (Safe new folder for results)",
        ["Browse"] = "Browse...",
        ["ScanFolders"] = "Scan & Pair Folders",
        ["IncludeSubfolders"] = "Include subfolders in new photo folders",
        ["ExcludePatrol"] = "Exclude patrol folders (巡視)",
        ["FacilitiesHeader"] = "Matched Dam Facilities",
        ["ColUse"] = "Use",
        ["ColOldFolder"] = "Last Year Folder",
        ["ColNewFolder"] = "New Year Photo Folder",
        ["ColExcel"] = "Excel Ledger (.xlsm)",
        ["ColOldPhotos"] = "Old Photos",
        ["ColNewPhotos"] = "New Photos",
        ["ColAction"] = "Change Pair",
        ["SelectAll"] = "Select All",
        ["SelectNone"] = "Clear All",
        ["NextStep"] = "Next →",
        ["PrevStep"] = "← Back",

        ["Step2Header"] = "Inspection Metadata (Auto-Extracted vs User Input)",
        ["Step2Desc"] = "Static facility fields are auto-extracted from last year's Excel. Enter this year's inspection date, time, and inspectors.",
        ["FacilityList"] = "Selected Facilities",
        ["AutoExtractedBadge"] = "AUTO-EXTRACTED FROM EXCEL",
        ["UserInputBadge"] = "USER INPUT (NEW YEAR)",
        ["FieldBureau"] = "Regional Bureau (地整)",
        ["FieldOffice"] = "Office (事務所)",
        ["FieldType"] = "Inspection Type (点検種別)",
        ["FieldMethod"] = "Inspection Method (点検手法)",
        ["FieldDate"] = "Inspection Date (点検年月日)",
        ["FieldStartTime"] = "Start Time (開始時刻)",
        ["FieldEndTime"] = "End Time (終了時刻)",
        ["FieldInspectors"] = "Inspectors (点検者)",
        ["PreviewReiwa"] = "Excel Format Preview:",
        ["PreviewForm7"] = "Form 7-1 / 7-2 Date:",
        ["UseExifBtn"] = "Auto-Fill Date/Time from New Photo EXIF",
        ["ApplyAllBtn"] = "Apply Date / Time / Inspectors to All Facilities",

        ["Step3Header"] = "Offline AI Photo Matching (DINOv2-large-reg)",
        ["Step3Desc"] = "Matches each new year photo to its exact spot in 様式6-1 and 様式6-2 using local offline DINOv2 embeddings + optimal 1-to-1 assignment.",
        ["ModelStatusTitle"] = "AI Model & Hardware Status",
        ["RefreshEnv"] = "Re-check Model / GPU",
        ["HighThreshold"] = "High Confidence Threshold",
        ["LowThreshold"] = "Needs Review Threshold",
        ["RunMatchingBtn"] = "Run AI Photo Matching",
        ["RunningStatus"] = "Processing...",
        ["LiveLogHeader"] = "Live Activity Log",
        ["CopyLogBtn"] = "Copy Log",

        ["Step4Header"] = "Visual Review & Manual Resolution",
        ["Step4Desc"] = "Verify AI matches side-by-side. Click any Top-5 suggestion or open the full photo gallery to reassign any image.",
        ["FilterAll"] = "All",
        ["FilterReview"] = "Needs Review / Unmatched",
        ["Filter61"] = "Form 6-1 (施設及び変状)",
        ["Filter62"] = "Form 6-2 (施設周辺)",
        ["OldRefLabel"] = "LAST YEAR REFERENCE (TARGET SLOT)",
        ["NewMatchLabel"] = "NEW YEAR MATCHED PHOTO",
        ["TopCandidatesLabel"] = "AI Top Suggestions (Click to Assign)",
        ["BrowseAllPhotosBtn"] = "Browse All New Photos...",
        ["KeepOldBtn"] = "Skip / Keep Old Photo",
        ["RestoreMatchBtn"] = "Use Matched Photo",
        ["SimilarityLabel"] = "Similarity",
        ["StatusHigh"] = "High Match",
        ["StatusReview"] = "Review",
        ["StatusLow"] = "Low",
        ["StatusUnmatched"] = "Unmatched",
        ["StatusSkipped"] = "Skipped",

        ["Step5Header"] = "Generate Output Folder & Update Excel Workbooks",
        ["Step5Desc"] = "Copies last year's folder structure into Generated Output, renames new photos into 様式6-1 / 様式6-2, and updates sheets 6-1, 6-2, 7-1, and 7-2 (shifting 今回調査 → 前回調査).",
        ["ExcelEngineLabel"] = "Excel Engine",
        ["EngineAuto"] = "Auto (Windows Excel COM → OpenXML fallback) [Recommended]",
        ["EngineCom"] = "Windows Excel COM Only (Preserves 100% VBA & layout)",
        ["EngineOpenpyxl"] = "OpenXML / openpyxl (No Excel required)",
        ["StartGenerateBtn"] = "Generate Reports & Update Excel",
        ["OpenOutputBtn"] = "Open Generated Folder",
        ["SummaryTitle"] = "Generation Summary",

        ["PickerTitle"] = "Select New Year Photo",
        ["PickerSubtitle"] = "Sorted by AI visual similarity to the target slot. Double-click or click Select.",
        ["PickerSelect"] = "Assign Selected Photo",
        ["PickerCancel"] = "Cancel",
        ["AlreadyAssigned"] = "Assigned",
        ["Unassigned"] = "Unused",
    };

    private static readonly Dictionary<string, string> Ja = new()
    {
        ["AppTitle"] = "WinterFrames",
        ["AppSubtitle"] = "砂防点検写真 AI自動仕分け・Excel台帳自動作成ツール",
        ["LangToggle"] = "English",
        ["Step1Title"] = "1. フォルダ選択",
        ["Step2Title"] = "2. 点検情報入力",
        ["Step3Title"] = "3. AI写真照合",
        ["Step4Title"] = "4. 結果確認・修正",
        ["Step5Title"] = "5. 生成・Excel更新",

        ["Step1Header"] = "前年度フォルダと今年度写真フォルダの選択",
        ["Step1Desc"] = "元のフォルダは一切変更しません。すべての出力は新しい「生成フォルダ」に安全に作成されます。",
        ["OldFolderLabel"] = "前年度フォルダ（例: R07・.xlsm・点検写真を含む親フォルダ）",
        ["NewFolderLabel"] = "今年度写真フォルダ（各堰堤の新規写真フォルダを含む親フォルダ）",
        ["OutFolderLabel"] = "出力（生成）フォルダ（新規作成される安全な出力先）",
        ["Browse"] = "参照...",
        ["ScanFolders"] = "フォルダをスキャン・自動ペアリング",
        ["IncludeSubfolders"] = "今年度フォルダ内のサブフォルダも検索する",
        ["ExcludePatrol"] = "巡視フォルダ（巡視）を除外する",
        ["FacilitiesHeader"] = "検出された砂防施設一覧",
        ["ColUse"] = "対象",
        ["ColOldFolder"] = "前年度フォルダ",
        ["ColNewFolder"] = "今年度写真フォルダ",
        ["ColExcel"] = "点検台帳 (.xlsm)",
        ["ColOldPhotos"] = "旧写真数",
        ["ColNewPhotos"] = "新写真数",
        ["ColAction"] = "ペア変更",
        ["SelectAll"] = "すべて選択",
        ["SelectNone"] = "選択解除",
        ["NextStep"] = "次へ →",
        ["PrevStep"] = "← 戻る",

        ["Step2Header"] = "点検情報の確認・入力（自動抽出／手入力）",
        ["Step2Desc"] = "地整・事務所等は前年度Excelから自動抽出されます。今年度の点検年月日・時刻・点検者を入力してください。",
        ["FacilityList"] = "選択中の施設",
        ["AutoExtractedBadge"] = "前年度Excelから自動抽出",
        ["UserInputBadge"] = "今年度 入力項目",
        ["FieldBureau"] = "地整",
        ["FieldOffice"] = "事務所",
        ["FieldType"] = "点検種別",
        ["FieldMethod"] = "点検手法",
        ["FieldDate"] = "点検年月日",
        ["FieldStartTime"] = "点検時刻（開始）",
        ["FieldEndTime"] = "点検時刻（終了）",
        ["FieldInspectors"] = "点検者",
        ["PreviewReiwa"] = "Excel記載プレビュー:",
        ["PreviewForm7"] = "様式7-1 / 7-2 日時:",
        ["UseExifBtn"] = "新写真のEXIFから日時を自動取得",
        ["ApplyAllBtn"] = "年月日・時刻・点検者を全施設に一括適用",

        ["Step3Header"] = "オフラインAI写真マッチング（DINOv2-large-reg）",
        ["Step3Desc"] = "ローカルのDINOv2モデルで今年度写真と前年度写真（様式6-1・6-2）を比較し、最適な1対1対応と候補を自動算出します。",
        ["ModelStatusTitle"] = "AIモデル・GPU環境ステータス",
        ["RefreshEnv"] = "環境を再確認",
        ["HighThreshold"] = "高信頼しきい値",
        ["LowThreshold"] = "要確認しきい値",
        ["RunMatchingBtn"] = "AI写真マッチングを実行",
        ["RunningStatus"] = "処理中...",
        ["LiveLogHeader"] = "実行ログ",
        ["CopyLogBtn"] = "ログをコピー",

        ["Step4Header"] = "マッチング結果の視覚確認・手動修正",
        ["Step4Desc"] = "前年度と今年度の写真を並べて確認できます。AI上位候補をクリックするか、全写真一覧から自由に差し替え可能です。",
        ["FilterAll"] = "すべて",
        ["FilterReview"] = "要確認・未一致",
        ["Filter61"] = "様式6-1（施設及び変状）",
        ["Filter62"] = "様式6-2（施設周辺）",
        ["OldRefLabel"] = "前年度 基準写真（配置先）",
        ["NewMatchLabel"] = "今年度 マッチ写真",
        ["TopCandidatesLabel"] = "AI推奨候補（クリックで即差替）",
        ["BrowseAllPhotosBtn"] = "すべての今年度写真から選択...",
        ["KeepOldBtn"] = "スキップ（旧写真を維持）",
        ["RestoreMatchBtn"] = "マッチ写真を使用",
        ["SimilarityLabel"] = "類似度",
        ["StatusHigh"] = "高一致",
        ["StatusReview"] = "要確認",
        ["StatusLow"] = "低一致",
        ["StatusUnmatched"] = "未一致",
        ["StatusSkipped"] = "スキップ",

        ["Step5Header"] = "生成フォルダ作成・Excel台帳自動更新",
        ["Step5Desc"] = "前年度フォルダ構成を生成フォルダにコピーし、様式6-1/6-2の写真を差し替えた上で、Excel（6-1・6-2・7-1・7-2の今回→前回シフト）を更新します。",
        ["ExcelEngineLabel"] = "Excel更新エンジン",
        ["EngineAuto"] = "自動（Windows Excel COM → OpenXMLフォールバック）【推奨】",
        ["EngineCom"] = "Windows Excel COM のみ（マクロ・書式を100%保持）",
        ["EngineOpenpyxl"] = "OpenXML / openpyxl（Excel未インストール環境向け）",
        ["StartGenerateBtn"] = "フォルダ生成・Excel更新を実行",
        ["OpenOutputBtn"] = "生成フォルダを開く",
        ["SummaryTitle"] = "処理結果サマリー",

        ["PickerTitle"] = "今年度写真を選択",
        ["PickerSubtitle"] = "AI類似度順に表示しています。ダブルクリックまたは「選択」で割り当てます。",
        ["PickerSelect"] = "この写真を割り当て",
        ["PickerCancel"] = "キャンセル",
        ["AlreadyAssigned"] = "割当済",
        ["Unassigned"] = "未割当",
    };
}
