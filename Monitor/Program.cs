using System.Runtime.InteropServices;
using NAudio.CoreAudioApi;
using NAudio.CoreAudioApi.Interfaces;

using var wake = new EventWaitHandle(false, EventResetMode.AutoReset, Config.Signal, out var first);
if (!first)
{
    wake.Set();
    return;
}

Directory.CreateDirectory(Config.Folder);
var errors = Path.Combine(Config.Folder, "last-error.txt");
var events = new Notifications(wake);
using var audio = new MMDeviceEnumerator();
Marshal.ThrowExceptionForHR(audio.RegisterEndpointNotificationCallback(events));
int retries = 0;
while (true)
{
    List<string> failures = [];
    try
    {
        var routes = Config.Load();
        if (routes.Count > 0)
        {
            var outputs = Config.Devices(audio, DataFlow.Render).Select(x => x.Id).ToHashSet();
            foreach (var mic in audio.EnumerateAudioEndPoints(DataFlow.Capture, DeviceState.Active))
            using (mic)
            {
                var route = routes.Find(r => r.Input.Id == mic.ID);
                if (route == null) continue;
                try { Listen.Apply(mic, route.Choose(outputs)); }
                catch (Exception e) { failures.Add($"{route.Input.Name} — {e.Message}"); }
            }
        }
    }
    catch (Exception e) { failures.Add(e.Message); }

    if (failures.Count > 0) File.WriteAllLines(errors, failures);
    else if (File.Exists(errors)) File.Delete(errors);

    // Retry transient failures during hotplug, then sleep until a new event.
    if (wake.WaitOne(failures.Count > 0 && retries++ < 3 ? 1500 : Timeout.Infinite))
    {
        retries = 0;
        while (wake.WaitOne(250)) { }
    }
    GC.KeepAlive(events);
}

sealed class Notifications(EventWaitHandle wake) : IMMNotificationClient
{
    public void OnDeviceAdded(string id) => wake.Set();
    public void OnDeviceRemoved(string id) => wake.Set();
    public void OnDeviceStateChanged(string id, DeviceState state) => wake.Set();
    public void OnDefaultDeviceChanged(DataFlow flow, Role role, string id) { }
    public void OnPropertyValueChanged(string id, PropertyKey key) { }
}

static class Listen
{
    static readonly Guid Group = new("24dbb0fc-9311-4b3d-9cf0-18ff155639d4");
    static readonly PropertyKey Target = new(Group, 0);
    static readonly PropertyKey Enabled = new(Group, 1);

    public static void Apply(MMDevice mic, string? output)
    {
        mic.GetPropertyInformation(StorageAccessMode.ReadWrite);
        var store = mic.Properties;
        bool enabled = store[Enabled]?.Value is true;
        bool changeTarget = output != null && store[Target]?.Value as string != output;
        if (!changeTarget && enabled == (output != null)) return;

        IntPtr value = IntPtr.Zero;
        try
        {
            if (changeTarget)
            {
                value = Marshal.StringToCoTaskMemUni(output);
                store.SetValue(Target, new PropVariant { vt = (short)VarEnum.VT_LPWSTR, pointerValue = value });
            }
            if (enabled != (output != null))
                store.SetValue(Enabled, new PropVariant {
                    vt = (short)VarEnum.VT_BOOL, boolVal = (short)(output == null ? 0 : -1)
                });
            store.Commit();
        }
        finally { Marshal.FreeCoTaskMem(value); }
    }
}
