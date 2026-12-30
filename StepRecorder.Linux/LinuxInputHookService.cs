using SharpHook;
using SharpHook.Data;

namespace StepRecorder.Linux;

internal sealed class LinuxInputHookService : IDisposable
{
    private readonly EventLoopGlobalHook _hook = new();

    public event Action<int, int>? LeftClick;
    public event Action<string>? KeyTyped;
    public event Action<string, bool>? KeyStateChanged;

    public Task? RunTask { get; private set; }

    public void Start()
    {
        _hook.MousePressed += (_, args) =>
        {
            if (args.Data.Button == MouseButton.Button1)
                LeftClick?.Invoke(args.Data.X, args.Data.Y);
        };
        _hook.KeyPressed += (_, args) =>
            KeyStateChanged?.Invoke(args.Data.KeyCode.ToString(), true);
        _hook.KeyReleased += (_, args) =>
            KeyStateChanged?.Invoke(args.Data.KeyCode.ToString(), false);
        _hook.KeyTyped += (_, args) =>
        {
            var keyChar = args.Data.KeyChar;
            if (!char.IsControl(keyChar))
                KeyTyped?.Invoke(keyChar.ToString());
        };

        RunTask = _hook.RunAsync();
    }

    public void Stop() => _hook.Stop();

    public void Dispose() => _hook.Dispose();
}
