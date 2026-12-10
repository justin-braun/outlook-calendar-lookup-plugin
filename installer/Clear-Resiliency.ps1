# Forgets any earlier "disabled" or "crashing" decision Outlook saved for Free Time Finder.
$ErrorActionPreference = 'SilentlyContinue'
$name = 'FreeTimeFinder'
foreach ($ver in '16.0','15.0') {
    foreach ($list in 'DisabledItems','CrashingAddinList') {
        $k = "HKCU:\Software\Microsoft\Office\$ver\Outlook\Resiliency\$list"
        if (Test-Path $k) {
            $item = Get-Item $k
            foreach ($n in $item.GetValueNames()) {
                $v = $item.GetValue($n)
                if ($v -is [byte[]] -and [Text.Encoding]::Unicode.GetString($v) -match $name) {
                    Remove-ItemProperty -Path $k -Name $n
                }
            }
        }
    }
}
