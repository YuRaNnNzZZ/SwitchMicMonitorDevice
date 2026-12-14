using System.Diagnostics;
using Microsoft.Win32;
using NAudio.CoreAudioApi;

static class Program
{
    [STAThread]
    static void Main(string[] args)
    {
        ApplicationConfiguration.Initialize();
        using var guard = new Mutex(true, @"Local\SwitchMicMonitorDevice.Settings", out var first);
        if (!first) return;
        try
        {
            using var form = new Editor();
            if (args.Contains("--check")) form.Check();
            else Application.Run(form);
        }
        catch (Exception e)
        {
            if (args.Contains("--check")) throw;
            MessageBox.Show(e.Message, "Ошибка настройки");
        }
    }
}

sealed class Editor : Form
{
    readonly List<Route> routes = Config.Load();
    readonly ComboBox inputs = new(), outputs = new();
    readonly ListBox queue = new() { IntegralHeight = false, HorizontalScrollbar = true };
    readonly CheckBox startup = new() { Text = "Запускать монитор при входе в Windows" };
    readonly Label status = new() { ForeColor = Color.DarkSlateGray };
    readonly Button add, remove, up, down;
    readonly string executable = Path.Combine(AppContext.BaseDirectory, "Monitor.exe");
    const string RunKey = @"Software\Microsoft\Windows\CurrentVersion\Run";
    const string AppName = "SwitchMicMonitorDevice";
    List<Endpoint> available = [];
    Endpoint? Input => inputs.SelectedItem as Endpoint;
    List<Endpoint>? Current => routes.Find(r => r.Input.Id == Input?.Id)?.Outputs;

    public Editor()
    {
        Text = "Прослушивание микрофона";
        Font = new Font("Segoe UI", 10);
        ClientSize = new Size(640, 480);
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;

        Place(new Label { Text = "Устройство записи" }, 20, 16, 580, 24);
        inputs.DropDownStyle = outputs.DropDownStyle = ComboBoxStyle.DropDownList;
        inputs.DropDownWidth = outputs.DropDownWidth = 600;
        Place(inputs, 20, 42, 470, 30);
        ActionButton("Обновить", 500, 39, Reload);
        Place(new Label { Text = "Очередь воспроизведения · выше в списке — выше приоритет" }, 20, 90, 600, 25);
        Place(queue, 20, 118, 470, 175);
        up = ActionButton("↑  Выше", 500, 118, () => MoveItem(-1));
        down = ActionButton("↓  Ниже", 500, 159, () => MoveItem(1));
        remove = ActionButton("Удалить", 500, 259, () =>
        {
            int i = queue.SelectedIndex;
            Current!.RemoveAt(i);
            ShowQueue(i);
        });
        Place(outputs, 20, 310, 470, 30);
        add = ActionButton("Добавить", 500, 307, () =>
        {
            if (outputs.SelectedItem is not Endpoint item || Input == null) return;
            if (Current == null) routes.Add(new(Input, []));
            Current!.Add(item with { Name = item.Name.Replace(" (недоступно)", "") });
            ShowQueue(Current.Count - 1);
        });
        Place(startup, 20, 355, 590, 30);
        using var key = Registry.CurrentUser.OpenSubKey(RunKey);
        startup.Checked = key?.GetValue(AppName) != null;
        Place(status, 20, 402, 465, 70);
        ActionButton("Сохранить", 500, 404, Save);
        inputs.SelectedIndexChanged += (_, _) => ShowQueue();
        queue.SelectedIndexChanged += (_, _) => Buttons();
        Reload();
    }

    void Place(Control control, int x, int y, int width, int height)
    {
        control.SetBounds(x, y, width, height);
        Controls.Add(control);
    }

    Button ActionButton(string text, int x, int y, Action click)
    {
        var button = new Button { Text = text };
        button.Click += (_, _) =>
        {
            try { click(); }
            catch (Exception e) { MessageBox.Show(this, e.Message, "Ошибка"); }
        };
        Place(button, x, y, 120, 34);
        return button;
    }

    void Reload()
    {
        using var audio = new MMDeviceEnumerator();
        var devices = Config.Devices(audio, DataFlow.Capture);
        available = Config.Devices(audio, DataFlow.Render, includeOffline: true);
        foreach (var route in routes)
            for (int i = 0; i < route.Outputs.Count; i++)
                if (route.Outputs[i].Resolve(available) is Endpoint current)
                    route.Outputs[i] = current;
        var previous = Input?.Id;
        foreach (var route in routes)
            if (!devices.Any(d => d.Id == route.Input.Id))
                devices.Add(route.Input with { Name = route.Input.Name + " (недоступно)" });
        inputs.Items.Clear();
        inputs.Items.AddRange(devices.ToArray());
        if (devices.Count > 0) inputs.SelectedIndex = Math.Max(0, devices.FindIndex(d => d.Id == previous));
        else ShowQueue();
    }

    void ShowQueue(int selection = -1)
    {
        var items = Current ?? [];
        queue.Items.Clear();
        foreach (var item in items)
            queue.Items.Add(available.Find(x => x.Id == item.Id)?.ToString() ?? item.Name + " (недоступно)");
        queue.SelectedIndex = Math.Min(selection, items.Count - 1);
        outputs.Items.Clear();
        foreach (var device in available)
            if (!items.Any(x => x.Id == device.Id)) outputs.Items.Add(device);
        if (outputs.Items.Count > 0) outputs.SelectedIndex = 0;
        status.Text = Input == null ? "Нет устройств записи." :
            Current == null ? "Очередь пуста. Настройки Windows сохранятся без изменений." :
            items.Count == 0 ? "После сохранения прослушивание отключится." :
            "Если все выходы недоступны, прослушивание отключится.";
        Buttons();
    }

    void Buttons()
    {
        int i = queue.SelectedIndex;
        up.Enabled = i > 0;
        down.Enabled = i >= 0 && i + 1 < queue.Items.Count;
        remove.Enabled = i >= 0;
        add.Enabled = Input != null && outputs.SelectedIndex >= 0;
    }

    void MoveItem(int offset)
    {
        int i = queue.SelectedIndex;
        var list = Current!;
        (list[i], list[i + offset]) = (list[i + offset], list[i]);
        ShowQueue(i + offset);
    }

    void Save()
    {
        if (!File.Exists(executable)) throw new FileNotFoundException(executable);
        Config.Save(routes);
        using var key = Registry.CurrentUser.CreateSubKey(RunKey);
        if (startup.Checked) key.SetValue(AppName, $"\"{executable}\"");
        else key.DeleteValue(AppName, false);
        using var process = Process.Start(executable);
        status.Text = "Очереди сохранены. Окно можно закрыть.";
    }

    public void Check()
    {
        if (!File.Exists(executable)) throw new FileNotFoundException(executable);
        var a = new Endpoint("a", "A");
        var b = new Endpoint("b", "B");
        var route = new Route(a, [a, b]);
        if (route.Choose([]) != null || route.Choose([b]) != "b" ||
            route.Choose([b, a]) != "a") throw new InvalidOperationException();
        if (Input == null || Current != null || outputs.Items.Count < 2) throw new InvalidOperationException("GUI check requires an unconfigured input and two outputs.");
        Console.WriteLine($"Inputs: {inputs.Items.Count}, outputs: {available.Count}");
        Opacity = 0;
        Show();
        add.PerformClick();
        add.PerformClick();
        var last = Current![1];
        up.PerformClick();
        if (Current[0] != last) throw new InvalidOperationException();
        remove.PerformClick();
        remove.PerformClick();
        if (Current.Count != 0 || queue.Items.Count != 0) throw new InvalidOperationException();
    }
}
