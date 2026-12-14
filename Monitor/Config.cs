using System.Text.Json;
using NAudio.CoreAudioApi;

public record Endpoint(string Id, string Name)
{
    [System.Text.Json.Serialization.JsonIgnore]
    public bool Offline { get; init; }
    public override string ToString() => Offline ? Name + " (недоступно)" : Name;

    public Endpoint? Resolve(List<Endpoint> devices)
    {
        var exact = devices.Find(d => d.Id == Id);
        if (exact != null) return exact;
        var matches = devices.Where(d => string.Equals(d.Name, Name, StringComparison.OrdinalIgnoreCase))
                             .Take(2).ToArray();
        return matches.Length == 1 ? matches[0] : null;
    }
}

public record Route(Endpoint Input, List<Endpoint> Outputs)
{
    public string? Choose(List<Endpoint> devices) =>
        Outputs.Select(x => x.Resolve(devices)).FirstOrDefault(d => d is { Offline: false })?.Id;
}

public static class Config
{
    public const string Signal = @"Local\SwitchMicMonitorDevice.Reload";
    public static readonly string Folder = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SwitchMicMonitorDevice");
    static readonly string FileName = Path.Combine(Folder, "routes.json");

    public static List<Route> Load() => File.Exists(FileName)
        ? JsonSerializer.Deserialize<List<Route>>(File.ReadAllText(FileName)) ?? throw new InvalidDataException()
        : [];

    public static void Save(List<Route> routes)
    {
        Directory.CreateDirectory(Folder);
        File.WriteAllText(FileName + ".tmp", JsonSerializer.Serialize(routes));
        File.Move(FileName + ".tmp", FileName, true);
    }

    public static List<Endpoint> Devices(MMDeviceEnumerator audio, DataFlow flow, bool includeOffline = false)
    {
        List<Endpoint> result = [];
        var states = includeOffline ? DeviceState.Active | DeviceState.Unplugged : DeviceState.Active;
        foreach (var device in audio.EnumerateAudioEndPoints(flow, states))
        using (device)
        {

            result.Add(new(device.ID, device.FriendlyName) { Offline = device.State != DeviceState.Active });
        }
        return result;
    }
}
