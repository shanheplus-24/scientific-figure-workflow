# Register explicitly licensed TrueType fonts in the real user's HKCU. A successful
# transaction checks loading and persistence, not which font Office will embed.
# Default is validation only. -Apply is a separate, explicit action in the user's terminal.
# -SelfTest runs a transaction against in-memory doubles; no GDI/registry/Office access.
[CmdletBinding()]
param([string]$Map, [string]$LogDir, [switch]$Apply, [switch]$SelfTest)
$ErrorActionPreference = 'Stop'

function Invoke-FontBatch($Pairs,$Read,$Store,$Restore,$Load,$Unload,$Notify) {
    $old = @{}; $added = New-Object System.Collections.ArrayList; $touched = New-Object System.Collections.ArrayList
    foreach ($name in $Pairs.Keys) { $old[$name] = & $Read $name }
    try {
        foreach ($name in $Pairs.Keys) {
            $n = & $Load $Pairs[$name]
            if ($n -lt 1) { throw "GDI refused to load '$name'" }
            [void]$added.Add($name)
            [void]$touched.Add($name)
            & $Store $name $Pairs[$name]
            $got = & $Read $name
            if (!$got.exists -or $got.value -cne $Pairs[$name]) { throw "Registry readback failed for '$name'" }
        }
        & $Notify
    } catch {
        $fail = $_.Exception.Message; $errors = @()
        for ($i=$touched.Count-1; $i -ge 0; $i--) {
            $name=$touched[$i]; try {
                & $Restore $name $old[$name]; $now=& $Read $name
                if ($now.exists -ne $old[$name].exists -or ($now.exists -and ($now.value -cne $old[$name].value -or $now.kind -ne $old[$name].kind))) { throw 'readback mismatch' }
            } catch { $errors += "restore ${name}: $_" }
        }
        for ($i=$added.Count-1; $i -ge 0; $i--) {
            try { & $Unload $Pairs[$added[$i]] } catch { $errors += "unload $($added[$i]): $_" }
        }
        try { & $Notify } catch { $errors += "notify: $_" }
        if ($errors) { throw "$fail; rollback INCOMPLETE: $($errors -join '; ')" }
        throw "$fail; transaction rolled back"
    }
}
if ($SelfTest) {
    if ($Apply -or $Map -or $LogDir) { throw 'SelfTest cannot be combined with other actions' }
    foreach ($mode in 'success','load-failure','write-failure','readback-failure') {
        $reg=@{A='old'}; $loads=New-Object System.Collections.ArrayList; $pairs=[ordered]@{A='new';B='second'}
        $read={param($n) @{exists=$reg.ContainsKey($n);value=$reg[$n];kind='String'}}
        $store={param($n,$v) $reg[$n]=$v; if ($n -eq 'B' -and $mode -eq 'write-failure') { throw 'simulated write failure' }; if ($n -eq 'B' -and $mode -eq 'readback-failure') { $reg[$n]='wrong' } }
        $restore={param($n,$v) if ($v.exists) {$reg[$n]=$v.value} else {$reg.Remove($n)} }
        $load={param($v) if ($mode -eq 'load-failure' -and $v -eq 'second') {return 0}; [void]$loads.Add($v);return 1}
        $unload={param($v) $loads.Remove($v)}; $caught=$false
        try {Invoke-FontBatch $pairs $read $store $restore $load $unload {}} catch {if ($_.Exception.Message -notmatch 'transaction rolled back') {throw}; $caught=$true}
        if ($mode -eq 'success') {if ($caught -or $reg.A -ne 'new' -or $reg.B -ne 'second' -or $loads.Count -ne 2) {throw 'success test failed'}}
        elseif (!$caught -or $reg.Count -ne 1 -or $reg.A -ne 'old' -or $loads.Count) {throw "$mode test failed"}
        "PASS $mode"
    }
    return
}
if (!$Map) {throw 'Supply -Map (and -LogDir with -Apply)'}
$json=Get-Content -LiteralPath $Map -Raw -Encoding UTF8 | ConvertFrom-Json
if ($json -isnot [pscustomobject]) {throw 'Map must be a JSON object'}
$pairs=[ordered]@{}
foreach ($prop in $json.PSObject.Properties) {
    if (!$prop.Name.Trim() -or $prop.Value -isnot [string]) {throw 'Invalid mapping'}
    $item=Get-Item -LiteralPath $prop.Value
    if ($item.PSIsContainer -or $item.Extension -ine '.ttf') {throw "Expected a TrueType file: $item"}
    $fs=$item.OpenRead(); try { $hdr=New-Object byte[] 4; if ($fs.Read($hdr,0,4) -ne 4 -or [BitConverter]::ToString($hdr) -ne '00-01-00-00') {throw "Not a TrueType sfnt: $item"} } finally {$fs.Dispose()}
    $pairs.Add($prop.Name,$item.FullName)
}
if (!$pairs.Count) {throw 'Empty map'}
if (!$Apply) {"Validated $($pairs.Count) file header(s); no registry change, font loading or installation."; return}
if (!$LogDir) {throw 'An explicit backup/log directory is required with -Apply'}
if (Get-Process -Name WINWORD,POWERPNT -ErrorAction SilentlyContinue) {throw 'Close Word and PowerPoint before applying font registrations'}
$keyName='Software\Microsoft\Windows NT\CurrentVersion\Fonts'
$rk=[Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($keyName,$true)
if (!$rk) {throw 'HKCU font key unavailable; no changes made'}
try {
    [void][IO.Directory]::CreateDirectory($LogDir); $stamp=[Guid]::NewGuid().ToString('N'); $backup=Join-Path $LogDir "hkcu_fonts_$stamp.reg"; $log=Join-Path $LogDir "font_result_$stamp.log"
    & reg.exe export "HKCU\$keyName" $backup | Out-Null
    if ($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath $backup -PathType Leaf) -or (Get-Item -LiteralPath $backup).Length -eq 0) {throw 'Registry backup failed; no changes made'}
    if (!('FontRegistrationTransaction' -as [type])) {Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class FontRegistrationTransaction {
 [DllImport("gdi32.dll",CharSet=CharSet.Unicode)] public static extern int AddFontResourceW(string p);
 [DllImport("gdi32.dll",CharSet=CharSet.Unicode)] public static extern bool RemoveFontResourceW(string p);
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] public static extern IntPtr SendMessageTimeoutW(IntPtr h,uint m,UIntPtr w,IntPtr l,uint f,uint t,out UIntPtr r);
}
'@
    }
    $read={param($n) $ex=$rk.GetValueNames() -contains $n; if($ex){@{exists=$true; value=$rk.GetValue($n,$null,[Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames);kind=$rk.GetValueKind($n)}} else {@{exists=$false;value=$null;kind=$null}}}
    $store={param($n,$v) $rk.SetValue($n,$v,[Microsoft.Win32.RegistryValueKind]::String); $rk.Flush()}
    $restore={param($n,$v) if ($v.exists) {$rk.SetValue($n,$v.value,$v.kind)} else {$rk.DeleteValue($n,$false)}; $rk.Flush()}
    $load={param($p) [FontRegistrationTransaction]::AddFontResourceW($p)}
    $unload={param($p) if (![FontRegistrationTransaction]::RemoveFontResourceW($p)) {throw 'GDI unload failed'}}
    $notify={$r=[UIntPtr]::Zero; [void][FontRegistrationTransaction]::SendMessageTimeoutW([IntPtr]0xffff,0x1d,[UIntPtr]::Zero,[IntPtr]::Zero,2,2000,[ref]$r)}
    # Do not unload pre-existing fonts: their process owners and reference counts are unknown.
    try {Invoke-FontBatch $pairs $read $store $restore $load $unload $notify} catch { [IO.File]::WriteAllText($log,"FAILED: $_`nBackup: $backup"); throw }
    [IO.File]::WriteAllText($log,"Registry readback and GDI registration succeeded. Backup: $backup`nOffice embedding and cache refresh are not verified.")
    "Registered $($pairs.Count) font(s); backup: $backup. Restart applications and verify the actual embedded font program."
} finally {$rk.Dispose()}
