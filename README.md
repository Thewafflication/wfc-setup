# WFC Setup

Visual Basic 6 classes and a form for setup programs that look and work like
the setup wizards Windows has always had: a picture at the side, Back, Next and
Cancel, a license, options, a summary, a progress bar with a log, and a last
page. You add the source files to your project, and
[WFC](https://github.com/Thewafflication/wfc) compiles them with it into one
.exe.

The library shows the pages and runs the steps. What is installed, and how, is
the application's: it knows nothing of packages. For
[WPM](https://github.com/Thewafflication/wpm) there is an adapter,
[`wpm/WpmSetup.cls`](wpm/WpmSetup.cls), and the first real setup program built
with both: [WPM's own](installers/wpm/README.md).

| File | What it is |
| --- | --- |
| `WfcSetup.cls` | The wizard. Declare it `WithEvents`. |
| `frmWfcSetup.frm` | Its window. |
| `WfcSetupSteps.cls` | The work, one step after the other: programs without a window, and procedures of yours. |
| `WfcSetupProcess.cls` | A hidden program and what it prints. |
| `WfcSetupQuiet.cls` | Runs the steps without a window, for a silent setup. |
| `WfcSetupWorker.cls` | Has the steps done by a second process with administrator rights. |
| `WfcSetupSystem.bas` | Files, hashes, versions, command lines, carried files. |

## Install

Take this repository as a submodule, or install the files with WPM.
Each release is a signed [WPM](https://github.com/Thewafflication/wpm) repository:

```powershell
curl.exe -LO https://github.com/Thewafflication/wfc-setup/releases/latest/download/wfc-release.public
wpm trust add wfc-release.public
wpm repo add https://github.com/Thewafflication/wfc-setup/releases/latest/download
wpm update
wpm install wfc-setup
```

The files are in `lib\wfcsetup\<version>` of WFC then (`%WFC_HOME%`, else
`%ProgramFiles%\WFC`), or in `%LOCALAPPDATA%\Programs\WFC` if you may not write
there; WPM says which. Add them to your project. A newer version gets a folder
beside it. Removing WFC removes these files too.

## A setup program

[`example/`](example/ExampleSetup.cls) is a complete small one. The heart of it:

```vb
Private WithEvents wizard As WfcSetup
Private WithEvents work As WfcSetupSteps

Public Sub Show()
    Set wizard = New WfcSetup
    wizard.ProductName = "Notes"
    wizard.WelcomeText = "Notes keeps short texts in a folder of yours."
    wizard.LicenseText = ResourceText("license")
    wizard.AddChoice "options", "short", "A &short set", "Three notes.", True
    wizard.AddCheck "options", "readme", "Write a &readme too", "", True
    wizard.ShowFolder = True
    wizard.Folder = PathJoin(Environ$("LOCALAPPDATA"), "Programs\Notes")
    wizard.SkipPage "action"
    wizard.Show
End Sub

Private Sub wizard_Install()
    Set work = New WfcSetupSteps
    work.AddCommand "check", "Checking", 1, "tool.exe --check", True
    work.AddTask "files", "Writing the notes", 3
    wizard.Run work
End Sub
```

The pages come in this order: `welcome`, `license`, `options`, `action` (what to
do when the product is there already), `ready`, `progress`, `finish`. `SkipPage`
leaves one out, and the license page goes by itself without a text.

- `PageShowing` lets you change texts and choices, `PageLeaving` lets you
  refuse Next with a message, and `Summing` fills the ready page.
- A step has a **weight**, the time it takes compared with the others. With
  `mayCancel` it is ended in the middle when the user cancels, so give that only
  to steps before the first change. Cancel then really means that nothing
  happened, and later it is gray.
- `Output` gives you each line a program prints, to turn into a status and a
  share of the step; `StepEnded` turns an exit code into a message.
- A long procedure of yours does a part of its work and calls `DoAgain`.

### Administrator rights

The wizard keeps the rights of the user. Set `NeedsAdministrator` for the
shield on the button, and call `RunElevated` instead of `Run`: Windows asks, and
the same .exe starts once more without a window, does the steps, and reports to
the window that is there. Your `Sub Main` must understand the arguments you
give it and `/worker:<folder>`; see [`example/ExampleMain.bas`](example/ExampleMain.bas).

### Carried files and pictures

`tools/New-ResourceFile.ps1` puts files into the `.res` file of the project:

```powershell
./tools/New-ResourceFile.ps1 -Output app.res -Items license=LICENSE.txt, side=side.bmp, tool=tool.exe
```

`SideImage` (172 x 390 pixels) and `CornerImage` (40 x 40) name bitmaps in it; with
`side@150` and `side@200` they stay sharp on screens with more pixels to the
inch. Without pictures the wizard draws a plain one in the `Accent` color.
`SaveResource` unpacks a file and checks it against the hash the tool stored.

### Building

```powershell
wfc build App.vbp -o app-setup.exe --native
./tools/Add-WindowsStyles.ps1 -Path app-setup.exe -Icon app.ico
```

The second line gives the program the manifest for the present look of
buttons and boxes, and its icon. **Sign after that, not before.** WFC up to
0.9.20 does not find its project any more in an .exe that something was
appended to, as signing does: try the signed file before you give it away.

## Tests

```powershell
./tests/Run-Tests.ps1
```

The windows open on a desktop of their own, so nothing appears on the screen.
[`installers/wpm/README.md`](installers/wpm/README.md) tells about the tests of
the WPM installer.

A release: raise `VERSION`, write `docs/releases/<version>.md`, and push a tag with
the version. The workflow Release tests, signs, publishes, and installs from the
public address. Started by hand it publishes nothing.

## Limits

- Windows Vista or later, if the `wfc.exe` that builds the program makes programs
  for it; WFC up to 0.9.21 needs Windows 10.
- Programs of the released WFC need the Visual C++ runtime; see
  [`installers/wpm/README.md`](installers/wpm/README.md#building) for a build
  without that.
- WFC programs do not start when the temporary folder has letters outside the
  code page of the PC.
- Options that begin with `--` belong to the WFC runtime; use `/option`.

## License

GNU General Public License, version 3: see [LICENSE](LICENSE).
