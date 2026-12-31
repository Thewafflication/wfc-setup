# Dot-source this. Invoke-Hidden runs a program on a desktop of its own, so no
# window shows in front of whoever works on the PC.

if (-not ('WfcSetup.Desktop' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace WfcSetup {
public static class Desktop {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct Startup {
        public int Size; public string Reserved, Desktop, Title;
        public int X, Y, Width, Height, Columns, Rows, Fill, Flags;
        public short Show, Reserved2; public IntPtr Reserved3, Input, Output, Error;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct Info { public IntPtr Process, Thread; public int ProcessId, ThreadId; }
    [DllImport("user32", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern IntPtr CreateDesktopW(string name, IntPtr a, IntPtr b, int flags, uint access, IntPtr security);
    [DllImport("user32")] static extern bool CloseDesktop(IntPtr desktop);
    [DllImport("kernel32", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CreateProcessW(string file, System.Text.StringBuilder command, IntPtr a, IntPtr b,
        bool inherit, int flags, IntPtr environment, string folder, ref Startup startup, out Info info);
    [DllImport("kernel32")] static extern int WaitForSingleObject(IntPtr handle, int milliseconds);
    [DllImport("kernel32")] static extern bool GetExitCodeProcess(IntPtr process, out int code);
    [DllImport("kernel32")] static extern bool TerminateProcess(IntPtr process, int code);
    [DllImport("kernel32")] static extern bool CloseHandle(IntPtr handle);

    // The exit code, or -99 when it took too long and was ended.
    public static int Run(string command, string environment, int milliseconds) {
        string name = "wfc-setup-" + Guid.NewGuid().ToString("N");
        IntPtr desktop = CreateDesktopW(name, IntPtr.Zero, IntPtr.Zero, 0, 0x10000000, IntPtr.Zero);
        if (desktop == IntPtr.Zero) throw new System.ComponentModel.Win32Exception();
        IntPtr block = Marshal.StringToHGlobalUni(environment);
        try {
            Startup startup = new Startup(); Info info;
            startup.Size = Marshal.SizeOf(startup); startup.Desktop = name;
            if (!CreateProcessW(null, new System.Text.StringBuilder(command), IntPtr.Zero, IntPtr.Zero, false,
                    0x400 | 0x08000000, block, null, ref startup, out info))
                throw new System.ComponentModel.Win32Exception();
            int code = -99;
            if (WaitForSingleObject(info.Process, milliseconds) == 0) GetExitCodeProcess(info.Process, out code);
            else TerminateProcess(info.Process, 99);
            CloseHandle(info.Process); CloseHandle(info.Thread);
            return code;
        } finally { Marshal.FreeHGlobal(block); CloseDesktop(desktop); }
    }
}
}
'@
}

function Invoke-Hidden {
    param(
        [Parameter(Mandatory)][string]$Program,
        [string[]]$Arguments = @(),
        [hashtable]$Environment = @{},
        [int]$Seconds = 60
    )
    $variables = [ordered]@{}
    foreach ($one in [Environment]::GetEnvironmentVariables().GetEnumerator()) { $variables[[string]$one.Key] = $one.Value }
    foreach ($one in $Environment.GetEnumerator()) { $variables[[string]$one.Key] = $one.Value }
    $block = (($variables.GetEnumerator() | Sort-Object Key | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join "`0") + "`0`0"
    $words = @($Program) + $Arguments | ForEach-Object { if ($_ -match '[\s]' -or $_ -eq '') { "`"$_`"" } else { $_ } }
    [WfcSetup.Desktop]::Run(($words -join ' '), $block, $Seconds * 1000)
}

# Runs a program with a UI script. `print` in the script is not needed: each
# `get` line writes to the file that the script's program puts out.
function Invoke-Ui {
    param(
        [Parameter(Mandatory)][string]$Program,
        [string[]]$Arguments = @(),
        [Parameter(Mandatory)][string[]]$Script,
        [Parameter(Mandatory)][string]$Folder,
        [hashtable]$Environment = @{},
        [int]$Seconds = 60
    )
    $null = New-Item -ItemType Directory -Force "$Folder/shots"
    $file = Join-Path $Folder 'ui.txt'
    [IO.File]::WriteAllLines($file, $Script)
    $output = Join-Path $Folder 'output.txt'
    $command = @($Program) + $Arguments + @('--ui-script', $file, '--screenshots', "$Folder\shots") |
        ForEach-Object { "`"$_`"" }
    # (cmd gives the output a file; the window is on the hidden desktop too.)
    [IO.File]::WriteAllText("$Folder\run.cmd", "@$($command -join ' ') >`"$output`" 2>&1`r`n@exit /b %errorlevel%`r`n")
    $code = Invoke-Hidden -Program $env:ComSpec -Arguments @('/d', '/c', "$Folder\run.cmd") -Environment $Environment -Seconds $Seconds
    [pscustomobject]@{ Code = $code; Text = if (Test-Path $output) { [IO.File]::ReadAllText($output) } else { '' } }
}
