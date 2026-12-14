$ErrorActionPreference = 'Stop'
$bin = Join-Path $PSScriptRoot 'Monitor/bin/Release/net10.0-windows'
Add-Type -Path "$bin/NAudio.Core.dll"
Add-Type -Path "$bin/NAudio.Wasapi.dll"
Add-Type -Path "$bin/Monitor.dll"
$route = [System.Text.Json.JsonSerializer]::Deserialize('{"Input":{"Id":"mic","Name":"Mic"},"Outputs":[{"Id":"buds","Name":"Buds"},{"Id":"old","Name":"Headset"}]}', [Route])
$devices = [System.Collections.Generic.List[Endpoint]]::new()
function Assert-Choice([string]$expected) {
    $actual = $route.Choose($devices)
    if ($actual -ne $expected -and !(!$actual -and !$expected)) { throw "Expected '$expected', got '$actual'" }
}
$devices.Add([Endpoint]::new('new','Headset'))
Assert-Choice 'new'
$devices.Add([Endpoint]::new('other','Headset'))
Assert-Choice ''
$devices.Add([Endpoint]::new('old','Renamed'))
Assert-Choice 'old'
$devices.Add([Endpoint]::new('buds','Buds'))
Assert-Choice 'buds'
$devices.Clear()
Assert-Choice ''
