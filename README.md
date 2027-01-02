# WFC Git

A Visual Basic 6 class for Git: status, stage, commit, diff, log, branches,
fetch, pull and push. It runs the `git.exe` of the PC and reads what it
prints, so it works with the settings, hooks and sign-ins that the user has.
[WFC](https://github.com/Thewafflication/wfc) compiles it, and [WFC
Editor](https://github.com/Thewafflication/wfc-editor) has its Source Control
panel from it.

Use it in one of two ways:

- Add `WfcGit.cls` to your project.
- Build `wfcgit.vbp`, an ActiveX DLL, and refer to that from any language that
  uses COM: `wfc build wfcgit.vbp -o wfcgit.dll`. Register it with
  `regsvr32 wfcgit.dll`; its class is `WfcGitLibrary.WfcGit`.

## Install

Each release is a signed [WPM](https://github.com/Thewafflication/wpm) repository:

```powershell
curl.exe -LO https://github.com/Thewafflication/wfc-git/releases/latest/download/wfc-release.public
wpm trust add wfc-release.public
wpm repo add https://github.com/Thewafflication/wfc-git/releases/latest/download
wpm update
wpm install wfc-git
```

The files are in `lib\wfcgit\<version>` of WFC then (`%WFC_HOME%`, else
`%ProgramFiles%\WFC`), or in `%LOCALAPPDATA%\Programs\WFC` if you may not write
there; WPM says which. Add `WfcGit.cls` from there. A newer version gets a folder
beside it. Removing WFC removes these files too.

## Example

```vb
Dim git As New WfcGit, i As Long
If Not git.Available Then Exit Sub
If Not git.OpenFolder(App.Path) Then Exit Sub

If git.ReadStatus() Then
    Debug.Print "On " & git.Branch
    For i = 0 To git.FileCount - 1
        Debug.Print git.FileStaged(i) & git.FileChanged(i) & " " & git.FilePath(i)
    Next i
End If

If git.Stage("Main.frm") Then
    If Not git.Commit("Center the window") Then MsgBox git.ErrorText
End If
```

A hook or a server may take its time. In the background the form stays alive:

```vb
git.Background = True
Call git.Push
tmrGit.Enabled = True

Private Sub tmrGit_Timer()
    If git.Running Then Exit Sub
    tmrGit.Enabled = False
    If Not git.Succeeded Then MsgBox git.ErrorText
End Sub
```

## Members

| Member | Meaning |
|---|---|
| `Program`, `Available` | The path of `git.exe`, found by itself or set by you |
| `OpenFolder`, `CreateRepository`, `Root` | The repository a folder is in |
| `ReadStatus` | Reads the state; then see the next two rows |
| `Branch`, `Upstream`, `Ahead`, `Behind`, `Unborn` | The branch, and how far it is from its upstream |
| `FileCount`, `FilePath`, `FileOldPath`, `FileStaged`, `FileChanged` | The changed files, with git's letters |
| `Stage`, `StageAll`, `Unstage`, `Discard` | One path, or several with `vbLf` between them |
| `Commit message, amend` | Commits what is staged |
| `Diff path, staged`, `CommittedText path` | What changed, and the last committed content |
| `ReadLog most, path`, `LogCount`, `LogHash`, `LogAuthor`, `LogDate`, `LogSubject` | The last commits |
| `ReadBranches`, `BranchCount`, `BranchName`, `SwitchBranch`, `CreateBranch` | Local branches |
| `Fetch`, `Pull`, `Push` | The remote. `Pull` only moves forward, and `Push` never overwrites |
| `Run arguments`, `Output` | Any other command of git |
| `Background`, `Running`, `Succeeded`, `Cancel` | `Commit`, `Fetch`, `Pull` and `Push` without waiting |
| `ErrorText`, `ExitCode` | Why something failed |

`Discard` loses changes for good, as `git checkout` does: ask your user first.

Git for Windows 2.26 or newer is needed.

## Test

The repository is WFC's submodule `tools/wfc-git`, and WFC's build runs its
tests. From a WFC build folder:

```powershell
ctest -C Debug -L git
```

A release: raise `VERSION`, write `docs/releases/<version>.md`, and push a tag with
the version. The workflow Release tests, signs, publishes, and installs from the
public address. Started by hand it publishes nothing.

## License

GPL-3.0, as WFC itself: see [LICENSE](LICENSE).
