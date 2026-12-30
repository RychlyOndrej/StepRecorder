using System.IO;
namespace StepRecorder.Models;

// ── Enums ─────────────────────────────────────────────────────────────────────

[Flags]
public enum ExportFormatFlags
{
    None = 0,
    PDF  = 1,
    MHT  = 2,
    Word = 4
}

public enum ImageSaveQuality { PNG, JPEG85, JPEG70, BMP, GIF, TIFF }
public enum DocumentLayout   { NumberedSteps, DetailedSteps, ScreenshotsOnly }

// ── HotkeyDefinition ──────────────────────────────────────────────────────────

public class HotkeyDefinition
{
    /// <summary>Combination of MOD_CONTROL / MOD_SHIFT / MOD_ALT / MOD_WIN.</summary>
    public uint Modifiers { get; set; }

    /// <summary>Windows virtual key code.</summary>
    public uint VirtualKey { get; set; }

    public string DisplayText
    {
        get
        {
            var parts = new List<string>();
            if ((Modifiers & 0x0002) != 0) parts.Add("Ctrl");
            if ((Modifiers & 0x0004) != 0) parts.Add("Shift");
            if ((Modifiers & 0x0001) != 0) parts.Add("Alt");
            if ((Modifiers & 0x0008) != 0) parts.Add("Win");

            parts.Add(FormatVirtualKey(VirtualKey));

            return string.Join("+", parts);
        }
    }

    public static HotkeyDefinition CtrlShift(char letter) => new()
    {
        Modifiers  = 0x0002 | 0x0004,
        VirtualKey = (uint)char.ToUpper(letter)
    };

    private static string FormatVirtualKey(uint key) => key switch
    {
        >= 0x41 and <= 0x5A => ((char)key).ToString(),
        >= 0x30 and <= 0x39 => ((char)key).ToString(),
        >= 0x60 and <= 0x69 => $"NumPad{key - 0x60}",
        >= 0x70 and <= 0x87 => $"F{key - 0x6F}",
        0x08 => "Backspace",
        0x09 => "Tab",
        0x0D => "Enter",
        0x1B => "Escape",
        0x20 => "Space",
        0x2E => "Delete",
        _ => $"Key{key:X2}"
    };
}

// ── AppSettings ───────────────────────────────────────────────────────────────

public class AppSettings
{
    // ---- Session ----
    public string OutputFolder { get; set; } = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "StepRecorder");

    public ExportFormatFlags ExportFormats { get; set; } =
        ExportFormatFlags.PDF | ExportFormatFlags.MHT | ExportFormatFlags.Word;
    public DocumentLayout    Layout        { get; set; } = DocumentLayout.NumberedSteps;
    public bool IncludeTimestamps  { get; set; } = true;
    public bool IncludeWindowTitles { get; set; } = true;
    public string DocumentAuthor   { get; set; } = Environment.UserName;
    public string UiLanguage       { get; set; } = "cs";
    public string UiTheme          { get; set; } = "light";

    // ---- Capture triggers ----
    public bool CaptureOnMouseClick { get; set; } = true;
    public bool CaptureOnHotkey     { get; set; } = true;

    // ---- Window / region ----
    /// <summary>Capture only the foreground (or target) window, excluding taskbar.</summary>
    public bool CaptureWindowOnly { get; set; } = true;

    /// <summary>For crop-mode: width in physical pixels.</summary>
    public int CropWidth  { get; set; } = 640;
    /// <summary>For crop-mode: height in physical pixels.</summary>
    public int CropHeight { get; set; } = 640;

    // ---- Hotkeys ----
    public HotkeyDefinition HotkeyFullCapture   { get; set; } = HotkeyDefinition.CtrlShift('F');
    public HotkeyDefinition HotkeyCropCapture   { get; set; } = HotkeyDefinition.CtrlShift('C');
    public HotkeyDefinition HotkeyStopRecording { get; set; } = HotkeyDefinition.CtrlShift('S');

    // ---- Annotations ----
    public bool   HighlightCursor        { get; set; } = true;
    public bool   ShowStepNumberBadge    { get; set; } = true;
    public int    CursorHighlightRadius  { get; set; } = 25;
    public string CursorHighlightColor   { get; set; } = "#FFFF0000"; // ARGB hex
    public bool   RecordKeystrokes       { get; set; } = true;
    public bool   RecordWindowName       { get; set; } = true;

    // ---- Image quality ----
    public ImageSaveQuality ImageQuality { get; set; } = ImageSaveQuality.PNG;
}
