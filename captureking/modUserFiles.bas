Attribute VB_Name = "modUserFiles"
Option Explicit

' The folder of the files the game writes: User\User.txt (the statistics),
' User\settings.cpt and game.tmp. It is the folder of the program, as the game
' was written. Where that is not writable (a game installed for every user in
' Program Files) it is a folder of the user's own, which starts with the
' User.txt that came with the game.
Public Function UserPath() As String
    Static folder As String
    If folder = "" Then
        folder = App.Path
        If Not CanWrite(folder) Then folder = OwnFolder(folder)
        ' Form_Load reports any error number it finds.
        Err.Clear
    End If
    UserPath = folder
End Function

Private Function CanWrite(ByVal folder As String) As Boolean
    Dim f As Integer
    On Error GoTo failed
    f = FreeFile
    Open folder & "\write.tmp" For Output As #f
    Close #f
    Kill folder & "\write.tmp"
    CanWrite = True
failed:
End Function

Private Function OwnFolder(ByVal installed As String) As String
    Dim folder As String
    folder = Environ$("LOCALAPPDATA")
    If folder = "" Then folder = Environ$("APPDATA")
    folder = folder & "\WFC Games"
    ' The folders exist from the second start on.
    On Error Resume Next
    MkDir folder
    folder = folder & "\captureking"
    MkDir folder
    MkDir folder & "\User"
    If Dir$(folder & "\User\User.txt") = "" Then
        FileCopy installed & "\User\User.txt", folder & "\User\User.txt"
    End If
    OwnFolder = folder
End Function
