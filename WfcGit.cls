VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WfcGit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' Git for Visual Basic 6 programs: this runs the git.exe of the PC and reads
' what it prints. Open a folder, call ReadStatus, then stage, commit and the
' rest. Methods return True when git did it; otherwise ErrorText says why.
'
' Paths are relative to Root and have backslashes. Texts are Unicode; git gets
' and gives UTF-8. File names and messages reach git in files, not on the
' command line, so no character in them means anything to the shell.
'
' Commit, Fetch, Pull and Push may take long. With Background = True they
' return at once: look at Running from a timer, then at Succeeded.

Private Declare Function OpenProcess Lib "kernel32" ( _
    ByVal access As Long, ByVal inherit As Long, ByVal processId As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" ( _
    ByVal process As Long, state As Long) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" ( _
    ByVal handle As Long, ByVal milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal handle As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long

Private Type FileEntry
    Path As String
    OldPath As String       ' of a renamed or copied file
    Staged As String        ' one letter, or " "
    Changed As String       ' one letter, or " "
End Type

Private Type LogEntry
    Hash As String
    Author As String
    When As String
    Subject As String
End Type

' Commit, Fetch, Pull and Push return before git is done.
Public Background As Boolean

Private gitPath As String
Private looked As Boolean
Private rootFolder As String
Private process As Long
Private processId As Long
Private jobFile As String       ' the start of the names of its files
Private exitState As Long
Private outText As String
Private errText As String

Private files() As FileEntry
Private filesFound As Long
Private entries() As LogEntry
Private entriesFound As Long
Private branches() As String
Private branchesFound As Long
Private headBranch As String
Private headUpstream As String
Private headAhead As Long
Private headBehind As Long
Private headEmpty As Boolean

Private Sub Class_Terminate()
    Cancel
End Sub

' ---- The program and the repository.

' The path of git.exe; "" when this PC has none.
Public Property Get Program() As String
    If Not looked Then
        looked = True
        gitPath = FindGit()
    End If
    Program = gitPath
End Property

Public Property Let Program(ByVal path As String)
    looked = True
    gitPath = path
End Property

Public Property Get Available() As Boolean
    Available = Len(Program) > 0
End Property

' The folder of the repository, without a backslash at its end.
Public Property Get Root() As String
    Root = rootFolder
End Property

' Finds the repository a folder is in. False when it is in none.
Public Function OpenFolder(ByVal folder As String) As Boolean
    rootFolder = ""
    ClearStatus
    If Right$(folder, 1) = "\" And Len(folder) > 3 Then folder = Left$(folder, Len(folder) - 1)
    rootFolder = folder
    If Run("rev-parse --show-toplevel") Then
        rootFolder = Replace(FirstLine(outText), "/", "\")
        OpenFolder = Len(rootFolder) > 0
    Else
        rootFolder = ""
    End If
End Function

' Makes a folder a repository and opens it.
Public Function CreateRepository(ByVal folder As String) As Boolean
    If Right$(folder, 1) = "\" And Len(folder) > 3 Then folder = Left$(folder, Len(folder) - 1)
    rootFolder = folder
    If Run("init --quiet") Then
        CreateRepository = OpenFolder(folder)
    Else
        rootFolder = ""
    End If
End Function

' git.exe in a folder of PATH, or where its installer puts it. (The folder of
' the project is not looked at: a program there is not to be trusted.)
Private Function FindGit() As String
    Dim folders() As String, i As Long, folder As String
    folders = Split(Environ$("PATH") & ";" & Environ$("ProgramW6432") & "\Git\cmd;" & _
        Environ$("ProgramFiles") & "\Git\cmd;" & _
        Environ$("LOCALAPPDATA") & "\Programs\Git\cmd", ";")
    For i = 0 To UBound(folders)
        folder = Trim$(Replace(folders(i), """", ""))
        If Mid$(folder, 2, 1) = ":" Or Left$(folder, 2) = "\\" Then
            If Right$(folder, 1) <> "\" Then folder = folder & "\"
            If IsFile(folder & "git.exe") Then
                FindGit = folder & "git.exe"
                Exit Function
            End If
        End If
    Next i
End Function

Private Function IsFile(ByVal path As String) As Boolean
    On Error GoTo Missing
    IsFile = (GetAttr(path) And vbDirectory) = 0
Missing:
End Function

' ---- The state of the files.

' Reads the branch and the changed files: Branch, FileCount, FilePath ...
Public Function ReadStatus() As Boolean
    Dim parts() As String, i As Long, item As String, words() As String
    ClearStatus
    If Not Run("status --porcelain=v2 --branch --untracked-files=all -z") Then Exit Function
    parts = Split(outText, vbNullChar)
    Do While i <= UBound(parts)
        item = parts(i)
        Select Case Left$(item, 1)
        Case "#"
            ReadBranchLine Mid$(item, 3)
        Case "?"
            AddFile Mid$(item, 3), "", "?", "?"
        Case "1"
            words = Split(item, " ", 9)
            AddFile words(8), "", Left$(words(1), 1), Mid$(words(1), 2, 1)
        Case "2"
            words = Split(item, " ", 10)
            i = i + 1
            AddFile words(9), parts(i), Left$(words(1), 1), Mid$(words(1), 2, 1)
        Case "u"
            words = Split(item, " ", 11)
            AddFile words(10), "", "U", "U"
        End Select
        i = i + 1
    Loop
    ReadStatus = True
End Function

Private Sub ReadBranchLine(ByVal text As String)
    Dim words() As String
    words = Split(text, " ")
    Select Case words(0)
    Case "branch.oid"
        headEmpty = words(1) = "(initial)"
    Case "branch.head"
        If words(1) <> "(detached)" Then headBranch = words(1)
    Case "branch.upstream"
        headUpstream = words(1)
    Case "branch.ab"
        headAhead = Val(Mid$(words(1), 2))
        headBehind = Val(Mid$(words(2), 2))
    End Select
End Sub

Private Sub ClearStatus()
    filesFound = 0
    headBranch = ""
    headUpstream = ""
    headAhead = 0
    headBehind = 0
    headEmpty = False
End Sub

Private Sub AddFile(ByVal path As String, ByVal oldPath As String, _
                    ByVal staged As String, ByVal changed As String)
    If filesFound = 0 Then
        ReDim files(0 To 15)
    ElseIf filesFound > UBound(files) Then
        ReDim Preserve files(0 To filesFound * 2)
    End If
    If staged = "." Or staged = "?" Then staged = " "
    If changed = "." Then changed = " "
    files(filesFound).Path = Replace(path, "/", "\")
    files(filesFound).OldPath = Replace(oldPath, "/", "\")
    files(filesFound).Staged = staged
    files(filesFound).Changed = changed
    filesFound = filesFound + 1
End Sub

' The branch in use; "" when the head is on none.
Public Property Get Branch() As String
    Branch = headBranch
End Property

' The branch of a remote it follows; "" when it follows none.
Public Property Get Upstream() As String
    Upstream = headUpstream
End Property

' Commits that the upstream does not have yet, and the other way round.
Public Property Get Ahead() As Long
    Ahead = headAhead
End Property

Public Property Get Behind() As Long
    Behind = headBehind
End Property

' Whether the branch has no commit yet.
Public Property Get Unborn() As Boolean
    Unborn = headEmpty
End Property

' The changed files, from 0 to FileCount - 1.
Public Property Get FileCount() As Long
    FileCount = filesFound
End Property

Public Property Get FilePath(ByVal index As Long) As String
    FilePath = files(index).Path
End Property

' The former path of a renamed file.
Public Property Get FileOldPath(ByVal index As Long) As String
    FileOldPath = files(index).OldPath
End Property

' What the next commit does with the file: "M" changes it, "A" adds, "D"
' deletes, "R" renames, "C" copies, "T" changes its type; "U" is a merge
' conflict and " " nothing.
Public Property Get FileStaged(ByVal index As Long) As String
    FileStaged = files(index).Staged
End Property

' What happened to the file beyond that, in the same letters; "?" is a file
' git does not know.
Public Property Get FileChanged(ByVal index As Long) As String
    FileChanged = files(index).Changed
End Property

' ---- Changing the next commit.

' `paths` holds one path, or several with vbLf between them.
Public Function Stage(ByVal paths As String) As Boolean
    Stage = RunPaths("add -A", paths)
End Function

Public Function StageAll() As Boolean
    StageAll = Run("add -A")
End Function

Public Function Unstage(ByVal paths As String) As Boolean
    Unstage = RunPaths("reset -q", paths)
End Function

' Gives files the content they have in the next commit (the one of the last
' commit when nothing is staged). What was changed is lost. Files that git
' does not know are left alone, which is an error.
Public Function Discard(ByVal paths As String) As Boolean
    Discard = RunPaths("checkout -q", paths)
End Function

' Commits what is staged. `amend` replaces the last commit.
Public Function Commit(ByVal message As String, _
                       Optional ByVal amend As Boolean = False) As Boolean
    If Not NewJob() Then Exit Function
    If Not WriteText(jobFile & ".in", message) Then Exit Function
    Commit = Launch("commit --quiet --file=" & Quoted(jobFile & ".in") & _
        IIf(amend, " --amend", ""))
End Function

' ---- Looking.

' What changed in a file, as git prints it: against the next commit, or with
' `staged` what the next commit changes. "" for every file.
Public Function Diff(ByVal path As String, _
                     Optional ByVal staged As Boolean = False) As String
    Dim text As String
    text = "diff --no-color --no-ext-diff"
    If staged Then text = text & " --cached"
    If Len(path) > 0 Then
        If Not Speakable(path) Then Exit Function
        text = text & " -- " & Quoted(Replace(path, "\", "/"))
    End If
    If Run(text) Then Diff = outText
End Function

' The content a file has in the last commit.
Public Function CommittedText(ByVal path As String) As String
    If Not Speakable(path) Then Exit Function
    If Run("show " & Quoted("HEAD:" & Replace(path, "\", "/"))) Then CommittedText = outText
End Function

' Reads the last commits: LogCount, LogHash ... For one file with `path`.
Public Function ReadLog(ByVal most As Long, Optional ByVal path As String = "") As Boolean
    Dim parts() As String, i As Long, text As String
    entriesFound = 0
    text = "log -z --no-color --date=iso-strict -n " & CStr(most) & _
        " --format=tformat:%h%x1f%an%x1f%ad%x1f%s"
    If Len(path) > 0 Then
        If Not Speakable(path) Then Exit Function
        text = text & " -- " & Quoted(Replace(path, "\", "/"))
    End If
    If Not Run(text) Then Exit Function
    ReadLog = True
    If Len(outText) = 0 Then Exit Function
    parts = Split(outText, vbNullChar)
    ReDim entries(0 To UBound(parts))
    For i = 0 To UBound(parts)
        If Len(parts(i)) > 0 Then AddLogEntry parts(i)
    Next i
End Function

Private Sub AddLogEntry(ByVal text As String)
    Dim words() As String
    words = Split(text, Chr$(31), 4)
    If UBound(words) < 3 Then Exit Sub
    entries(entriesFound).Hash = words(0)
    entries(entriesFound).Author = words(1)
    entries(entriesFound).When = Replace(Left$(words(2), 16), "T", " ")
    entries(entriesFound).Subject = words(3)
    entriesFound = entriesFound + 1
End Sub

Public Property Get LogCount() As Long
    LogCount = entriesFound
End Property

Public Property Get LogHash(ByVal index As Long) As String
    LogHash = entries(index).Hash
End Property

Public Property Get LogAuthor(ByVal index As Long) As String
    LogAuthor = entries(index).Author
End Property

' The time of the commit where it was made: "2026-12-30 14:05".
Public Property Get LogDate(ByVal index As Long) As String
    LogDate = entries(index).When
End Property

Public Property Get LogSubject(ByVal index As Long) As String
    LogSubject = entries(index).Subject
End Property

' ---- Branches.

Public Function ReadBranches() As Boolean
    Dim parts() As String, i As Long
    branchesFound = 0
    If Not Run("for-each-ref --format=%(refname:short) refs/heads") Then Exit Function
    parts = Split(outText, vbLf)
    ReDim branches(0 To UBound(parts) + 1)
    For i = 0 To UBound(parts)
        If Len(parts(i)) > 0 Then
            branches(branchesFound) = parts(i)
            branchesFound = branchesFound + 1
        End If
    Next i
    ReadBranches = True
End Function

Public Property Get BranchCount() As Long
    BranchCount = branchesFound
End Property

Public Property Get BranchName(ByVal index As Long) As String
    BranchName = branches(index)
End Property

' Goes to a branch that is there. git refuses when that would lose changes.
Public Function SwitchBranch(ByVal name As String) As Boolean
    If GoodBranchName(name) Then SwitchBranch = Run("checkout -q " & Quoted(name) & " --")
End Function

' Makes a branch from the commit in use and goes to it.
Public Function CreateBranch(ByVal name As String) As Boolean
    If GoodBranchName(name) Then CreateBranch = Run("checkout -q -b " & Quoted(name))
End Function

' Characters that git does not take in a branch name, and those the shell reads.
Private Function GoodBranchName(ByVal name As String) As Boolean
    Dim i As Long
    errText = "This is not a name for a branch: " & name
    exitState = 1
    If Len(name) = 0 Or Left$(name, 1) = "-" Then Exit Function
    For i = 1 To Len(name)
        If InStr(" ~^:?*[\""%" & vbTab & vbCr & vbLf, Mid$(name, i, 1)) > 0 Then Exit Function
    Next i
    errText = ""
    GoodBranchName = True
End Function

' ---- The remote.

Public Function Fetch() As Boolean
    If NewJob() Then Fetch = Launch("fetch --quiet --prune")
End Function

' Takes over the commits of the upstream. It never merges: when both sides have
' commits of their own, git says so.
Public Function Pull() As Boolean
    If NewJob() Then Pull = Launch("pull --quiet --ff-only")
End Function

' Sends the commits of the branch to its upstream. A branch without one gets
' the branch of the same name on `origin`. It never overwrites commits there.
Public Function Push() As Boolean
    Dim follows As Boolean
    follows = Run("rev-parse --abbrev-ref --symbolic-full-name @{upstream}")
    If Not NewJob() Then Exit Function
    If follows Then
        Push = Launch("push --quiet")
    Else
        Push = Launch("push --quiet --set-upstream origin HEAD")
    End If
End Function

' ---- Running git.

' Any other command: `git <arguments>` in the folder of the repository.
Public Function Run(ByVal arguments As String) As Boolean
    Dim kept As Boolean
    If Not NewJob() Then Exit Function
    kept = Background
    Background = False
    Run = Launch(arguments)
    Background = kept
End Function

' What the last command printed.
Public Property Get Output() As String
    Output = outText
End Property

' Why it failed, in the words of git.
Public Property Get ErrorText() As String
    ErrorText = Trim$(Replace(errText, vbLf, vbCrLf))
    Do While Right$(ErrorText, 2) = vbCrLf
        ErrorText = Left$(ErrorText, Len(ErrorText) - 2)
    Loop
End Property

Public Property Get ExitCode() As Long
    ExitCode = exitState
End Property

' Whether a command in the background is not done yet.
Public Property Get Running() As Boolean
    Dim state As Long
    If process = 0 Then Exit Property
    If WaitForSingleObject(process, 0) <> 0 Then
        Running = True
    Else
        Call GetExitCodeProcess(process, state)
        Finish state
    End If
End Property

' Whether the last command did what it should.
Public Property Get Succeeded() As Boolean
    Succeeded = process = 0 And exitState = 0
End Property

' Ends a command in the background with every program it started.
Public Sub Cancel()
    If process = 0 Then Exit Sub
    On Error Resume Next
    Call Shell("""" & Environ$("SystemRoot") & "\System32\taskkill.exe"" /F /T /PID " & _
        CStr(processId), vbHide)
    Call WaitForSingleObject(process, 5000)
    Finish -1
End Sub

' Room for a new command: false while another one runs.
Private Function NewJob() As Boolean
    Static serial As Long
    exitState = -1
    outText = ""
    If process <> 0 Then
        errText = "git is still busy with the command before."
    ElseIf Len(Program) = 0 Then
        errText = "There is no git.exe on this PC."
    ElseIf Len(rootFolder) = 0 Then
        errText = "No repository is open."
    Else
        errText = ""
        serial = serial + 1
        jobFile = Environ$("TEMP") & "\wfc-git-" & Hex$(GetCurrentProcessId()) & "-" & _
            Hex$(CLng(Timer * 100)) & "-" & CStr(serial)
        NewJob = True
    End If
End Function

' cmd.exe sends what git prints to files. No terminal is there to ask for a
' password; the credential helper of git may still show its own window.
Private Function Launch(ByVal arguments As String) As Boolean
    Dim command As String, task As Double, state As Long
    On Error GoTo Failed
    command = Quoted(Environ$("SystemRoot") & "\System32\cmd.exe") & _
        " /d /s /v:off /c ""set GIT_TERMINAL_PROMPT=0&& " & Quoted(gitPath) & _
        " -C " & Quoted(rootFolder & IIf(Right$(rootFolder, 1) = "\", "\", "")) & _
        " --literal-pathspecs -c core.quotepath=off " & arguments & _
        " <NUL >" & Quoted(jobFile & ".out") & " 2>" & Quoted(jobFile & ".err") & """"
    task = Shell(command, vbHide)
    processId = CLng(task)
    process = OpenProcess(&H101000, 0, processId)
    If process = 0 Then
        errText = "git did not start."
        Exit Function
    End If
    If Background Then
        Launch = True
        Exit Function
    End If
    Do While WaitForSingleObject(process, 1000) <> 0
    Loop
    Call GetExitCodeProcess(process, state)
    Finish state
    Launch = exitState = 0
    Exit Function
Failed:
    errText = "git did not start: " & Err.Description
End Function

Private Sub Finish(ByVal state As Long)
    Call CloseHandle(process)
    process = 0
    exitState = state
    outText = ReadText(jobFile & ".out")
    errText = ReadText(jobFile & ".err")
    If exitState <> 0 And Len(errText) = 0 Then errText = outText
    RemoveFile jobFile & ".out"
    RemoveFile jobFile & ".err"
    RemoveFile jobFile & ".in"
End Sub

Private Sub RemoveFile(ByVal path As String)
    On Error Resume Next
    Kill path
End Sub

' A command on paths, which git reads from a file.
Private Function RunPaths(ByVal arguments As String, ByVal paths As String) As Boolean
    Dim kept As Boolean
    If Len(paths) = 0 Or Not NewJob() Then Exit Function
    paths = Replace(Replace(paths, "\", "/"), vbLf, vbNullChar)
    If Not WriteText(jobFile & ".in", paths) Then Exit Function
    kept = Background
    Background = False
    RunPaths = Launch(arguments & " --pathspec-from-file=" & Quoted(jobFile & ".in") & _
        " --pathspec-file-nul")
    Background = kept
End Function

Private Function Quoted(ByVal text As String) As String
    Quoted = """" & text & """"
End Function

' Whether a path can stand on a command line: cmd.exe would put the value of
' a variable where the path says %NAME%.
Private Function Speakable(ByVal path As String) As Boolean
    Dim at As Long
    at = InStr(path, "%")
    If at > 0 Then at = InStr(at + 1, path, "%")
    Speakable = at = 0 And InStr(path, """") = 0
    If Not Speakable Then
        exitState = -1
        errText = "This path cannot be given to git: " & path
    End If
End Function

Private Function FirstLine(ByVal text As String) As String
    Dim at As Long
    at = InStr(text, vbLf)
    If at > 0 Then text = Left$(text, at - 1)
    FirstLine = Replace(text, vbCr, "")
End Function

' ---- Files in UTF-8.

Private Function ReadText(ByVal path As String) As String
    Dim f As Integer, data() As Byte
    On Error GoTo Failed
    f = FreeFile
    Open path For Binary Access Read As #f
    If LOF(f) > 0 Then
        ReDim data(0 To LOF(f) - 1)
        Get #f, , data
        ReadText = FromUtf8(data)
    End If
    Close #f
    Exit Function
Failed:
    On Error Resume Next
    If f > 0 Then Close #f
End Function

Private Function WriteText(ByVal path As String, ByVal text As String) As Boolean
    Dim f As Integer, data() As Byte
    On Error GoTo Failed
    f = FreeFile
    Open path For Binary Access Write As #f
    If Len(text) > 0 Then
        data = ToUtf8(text)
        Put #f, , data
    End If
    Close #f
    WriteText = True
    Exit Function
Failed:
    errText = Err.Description & ": " & path
    On Error Resume Next
    If f > 0 Then Close #f
End Function

Private Function FromUtf8(data() As Byte) As String
    Dim i As Long, n As Long, last As Long, code As Long, more As Long, text As String
    last = UBound(data)
    text = Space$(last + 1)
    Do While i <= last
        code = data(i)
        more = 0
        If code >= &HF0 Then
            more = 3
            code = code And 7
        ElseIf code >= &HE0 Then
            more = 2
            code = code And 15
        ElseIf code >= &HC0 Then
            more = 1
            code = code And 31
        End If
        i = i + 1
        Do While more > 0 And i <= last
            code = code * 64 + (data(i) And 63)
            i = i + 1
            more = more - 1
        Loop
        n = n + 1
        If code >= &H10000 Then
            code = code - &H10000
            Mid$(text, n, 1) = ChrW$(Signed(&HD800& + code \ 1024))
            n = n + 1
            code = &HDC00& + (code And 1023)
        End If
        Mid$(text, n, 1) = ChrW$(Signed(code))
    Loop
    FromUtf8 = Left$(text, n)
End Function

' ChrW takes the codes from 32768 on as negative numbers.
Private Function Signed(ByVal code As Long) As Long
    If code > 32767 Then code = code - 65536
    Signed = code
End Function

Private Function ToUtf8(ByVal text As String) As Byte()
    Dim data() As Byte, i As Long, n As Long, code As Long, second As Long
    ReDim data(0 To Len(text) * 3)
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1)) And &HFFFF&
        If code >= &HD800& And code < &HDC00& And i < Len(text) Then
            second = AscW(Mid$(text, i + 1, 1)) And &HFFFF&
            code = &H10000 + (code - &HD800&) * 1024 + (second - &HDC00&)
            i = i + 1
        End If
        If code < &H80 Then
            data(n) = code
        ElseIf code < &H800 Then
            data(n) = &HC0 Or (code \ 64)
            n = n + 1
            data(n) = &H80 Or (code And 63)
        Else
            If code < &H10000 Then
                data(n) = &HE0 Or (code \ 4096)
            Else
                data(n) = &HF0 Or (code \ 262144)
                n = n + 1
                data(n) = &H80 Or ((code \ 4096) And 63)
            End If
            n = n + 1
            data(n) = &H80 Or ((code \ 64) And 63)
            n = n + 1
            data(n) = &H80 Or (code And 63)
        End If
        n = n + 1
    Next i
    ReDim Preserve data(0 To n - 1)
    ToUtf8 = data
End Function
