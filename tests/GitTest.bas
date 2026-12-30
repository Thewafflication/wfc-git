Attribute VB_Name = "GitTest"
Option Explicit

' Drives WfcGit on a new repository in the folder of the command line, with a
' second repository as its remote.
Private git As WfcGit
Private folder As String

Private Sub WriteFile(ByVal name As String, ByVal text As String)
    Dim f As Integer
    f = FreeFile
    Open folder & "\work\" & name For Output As #f
    Print #f, text
    Close #f
End Sub

Private Sub Check(ByVal what As String, ByVal done As Boolean)
    Print what & ": " & IIf(done, "yes", "no")
    If Not done Then Print "  " & Split(git.ErrorText & vbCrLf, vbCrLf)(0)
End Sub

Private Sub ShowStatus()
    Dim i As Long
    Check "status", git.ReadStatus()
    Print "  on '" & git.Branch & "' behind '" & git.Upstream & "' +" & CStr(git.Ahead) & _
        " -" & CStr(git.Behind) & IIf(git.Unborn, " unborn", "")
    For i = 0 To git.FileCount - 1
        Print "  [" & git.FileStaged(i) & git.FileChanged(i) & "] " & Plain(git.FilePath(i)) & _
            IIf(Len(git.FileOldPath(i)) > 0, " from " & git.FileOldPath(i), "")
    Next i
End Sub

' Characters beyond ASCII as their numbers.
Private Function Plain(ByVal text As String) As String
    Dim i As Long, code As Long
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1)) And &HFFFF&
        If code > 126 Then Plain = Plain & "<" & Hex$(code) & ">" Else Plain = Plain & Chr$(code)
    Next i
End Function

Sub Main()
    Dim i As Long, message As String, lines() As String
    folder = Replace(Command$, """", "")
    Set git = New WfcGit
    Print "available: "; git.Available
    Check "open what is none", git.OpenFolder(folder & "\none")
    Check "status without a repository", git.ReadStatus()
    MkDir folder & "\work"
    Check "create", git.CreateRepository(folder & "\work")
    Print LCase$(Right$(git.Root, 5))
    Check "name", git.Run("config user.name Tester")
    Check "address", git.Run("config user.email tester@example.invalid")
    Check "line ends", git.Run("config core.autocrlf false")
    Check "signing", git.Run("config commit.gpgsign false")
    Check "hooks", git.Run("config core.hooksPath none")
    Check "first branch", git.Run("symbolic-ref HEAD refs/heads/main")
    Check "remote", git.Run("init -q --bare """ & folder & "\remote""")
    Check "origin", git.Run("remote add origin """ & folder & "\remote""")

    WriteFile "one.bas", "first"
    WriteFile "100% & more.bas", "second"
    WriteFile "it's [3].bas", "third"
    MkDir folder & "\work\sub folder"
    WriteFile "sub folder\two.bas", "fourth"
    ShowStatus
    Check "stage", git.Stage("one.bas" & vbLf & "100% & more.bas" & vbLf & "sub folder\two.bas")
    ShowStatus
    Check "unstage", git.Unstage("sub folder\two.bas")
    message = "A ""quoted"" caf" & ChrW$(233) & " " & ChrW$(&HD83D) & ChrW$(&HDE00) & _
        " & 100%" & vbCrLf & vbCrLf & "More of it."
    Check "commit", git.Commit(message)
    Check "stage all", git.StageAll()
    Check "commit", git.Commit("Second")
    ShowStatus
    Check "log", git.ReadLog(10)
    For i = 0 To git.LogCount - 1
        Print "  " & Plain(git.LogSubject(i)) & " by " & git.LogAuthor(i) & _
            IIf(git.LogDate(i) Like "####-##-## ##:##" And Len(git.LogHash(i)) > 6, " dated", " ?")
    Next i
    Check "log of a file", git.ReadLog(10, "sub folder\two.bas")
    Print "  "; git.LogCount

    WriteFile "one.bas", "changed"
    lines = Split(git.Diff("one.bas"), vbLf)
    For i = 5 To UBound(lines) - 1
        Print "  " & Replace(lines(i), vbCr, "")
    Next i
    Print "staged: " & CStr(Len(git.Diff("one.bas", True)))
    Print "committed: " & Replace(Replace(git.CommittedText("one.bas"), vbCr, ""), vbLf, "")
    Check "discard", git.Discard("one.bas")
    WriteFile "new.bas", "new"
    Check "discard what git does not know", git.Discard("new.bas")
    Kill folder & "\work\new.bas"
    ShowStatus
    Check "nothing to commit", git.Commit("Third")

    Check "push", git.Push()
    ShowStatus
    Check "branch", git.CreateBranch("feature/x")
    Check "bad branch", git.CreateBranch("a b & c")
    Name folder & "\work\one.bas" As folder & "\work\uno.bas"
    Check "stage all", git.StageAll()
    ShowStatus
    git.Background = True
    Check "commit in the background", git.Commit("Renamed")
    Check "at the same time", git.Run("status")
    Do While git.Running
    Loop
    Print "done: "; git.Succeeded
    git.Background = False
    Check "branches", git.ReadBranches()
    For i = 0 To git.BranchCount - 1
        Print "  " & git.BranchName(i)
    Next i
    Check "switch", git.SwitchBranch("main")
    Check "switch to none", git.SwitchBranch("nowhere")
    Check "merge", git.Run("merge -q feature/x")
    ShowStatus
    Check "fetch", git.Fetch()
    Check "pull", git.Pull()
    Check "push", git.Push()
    ShowStatus
    git.Program = ""
    Check "without git", git.ReadStatus()
End Sub
