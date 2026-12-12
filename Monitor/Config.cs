using System.Text.Json;
using NAudio.CoreAudioApi;

public record Endpoint(string Id, string Name)
{
    public override string ToString() => Name;
}

public record Route(Endpoint Input, List<Endpoint> Outputs)
{
    public string? Choose(HashSet<string> active) =>
        Outputs.FirstOrDefault(x => active.Contains(x.Id))?.Id;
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

            string suffix = device.State == DeviceState.Active ? "" : " (недоступно)";
            result.Add(new(device.ID, device.FriendlyName + suffix));
        }
        return result;
    }
}
