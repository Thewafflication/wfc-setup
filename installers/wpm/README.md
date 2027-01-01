# WPM Setup

One .exe with a wizard that installs WPM, with WPM. It carries `wpm.exe`, the
signed package of WPM and the public key of its releases. The carried WPM checks
and installs that package like any other, so WPM is on record afterwards and
`wpm list` shows it. The setup program copies nothing into WPM's folder and never
asks WPM to accept a package without a valid signature.

## What it does

1. Unpacks the three files into a new temporary folder. With administrator
   rights only administrators can write there.
2. `wpm trust add` and `wpm verify` in a data folder of their own. Until here
   Cancel works, and nothing on the PC has changed.
3. `wpm trust add` and `wpm install` with the real folders.
4. With "Get updates" checked, `wpm repo add` with the address of the releases.
5. Asks WPM for its record and starts the installed `wpm.exe` once.

It needs no internet connection. A WPM that is there is upgraded or repaired; a
newer one stays.

It runs on Windows Vista x64 (tried on a laptop: install, and the wizard closes
cleanly) if the `wfc.exe` that builds it makes programs for it. WFC up to 0.9.21
does not; see the [limits](../../README.md#limits).

| | For me | For all users |
| --- | --- | --- |
| Program | `%LOCALAPPDATA%\WPM` | `%ProgramFiles%\WPM` |
| Data | `%LOCALAPPDATA%\WPM\data` | `%ProgramData%\WPM` |
| Administrator rights | no | yes, Windows asks |

WPM chooses the folders and does not keep others when it upgrades itself, so the
wizard shows them and does not ask.

**Removal** needs a WPM that can remove itself. The package of 1.6.3 and earlier
deletes the data that WPM is using at that moment and fails, so a setup built
from it shows "Remove" in gray and says why. The build looks into the package for
that. After a removal the data folder stays.

## Without a window

```text
wpm-setup.exe /silent [/user | /allusers] [/remove] [/noupdates] [/log:<file>]
```

Without a scope it is `/allusers` with administrator rights and `/user` without.
The log goes to `%TEMP%\WPM setup.log` unless `/log` names a file. Windows is never
asked for rights.

| Code | Meaning |
| --- | --- |
| 0 | Done, or there was nothing to do (a newer WPM stays) |
| 1 | It did not work; the log has the reason |
| 2 | Cancelled |
| 3 | An option is not known |
| 4 | Not possible here: other architecture, `/user` with administrator rights, or a WPM that cannot remove itself |
| 5 | Administrator rights are needed |

A console does not wait for a program with windows; use
`start /wait wpm-setup.exe /silent` in a batch file.

## Building

```powershell
./Build-WpmInstaller.ps1 -Package wpm-x64-1.6.3.zip -Key wpm-release.public
```

makes `out/wpm-setup-x64-1.6.3.exe` for the architecture of the package.

**The C++ runtime.** A program that the released WFC builds needs
`MSVCP140.dll` and `VCRUNTIME140.dll`, and does not start on a Windows without the
"Visual C++ Redistributable" (error 0xC0000135). For a setup program that must run
everywhere, give `-Wfc` a `wfc.exe` with the runtime linked in:

```powershell
cmake -S wfc -B out -A x64 -DCMAKE_MSVC_RUNTIME_LIBRARY=MultiThreaded -DWFC_BUILD_TESTS=OFF
cmake --build out --config Release --target wfc
```

The build warns when the runtime is missing.

`art/draw.py` made the pictures out of WPM's own icon.

## Tests

```powershell
../../tests/Test-WpmInstaller.ps1 -Package <new.zip> -OldPackage <old.zip> `
    -Key wpm-release.public -Work <folder> [-RemoveScript <remove.cmd>]
```

runs the wizard and the silent setup with real packages. `/isolated:<folder>`
and `/registry:<key>` put WPM's folders and variables elsewhere, so the WPM of the
PC is not touched. `-RemoveScript` takes a `remove.cmd` that knows `--keep-data`,
to test removal before a release of WPM has it.
