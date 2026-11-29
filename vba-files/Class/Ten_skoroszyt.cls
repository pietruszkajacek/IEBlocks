VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Ten_skoroszyt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

Private Sub Workbook_Open()
    Application.ScreenUpdating = False
    ActiveWindow.Visible = False
    SplashUserForm.show
    'Application.WindowState = xlMaximized
    'Application.DisplayFullScreen = True
    Windows(ThisWorkbook.Name).Visible = True
    Application.ScreenUpdating = True

    MainUserForm.show
End Sub

Private Sub Workbook_Activate()
    If Not Main.gameStarted Then Exit Sub

    If Not Main.endGame Then Keys.bindKeys
    startTimer
End Sub

Private Sub Workbook_Deactivate()
    If Not Main.gameStarted Then Exit Sub

    stopTimer
    Keys.freeKeys
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error GoTo CleanupFailed
    Main.stopGame
    If TimerID = 0 Then Exit Sub

CleanupFailed:
    Cancel = True
    MsgBox "Nie uda³o siê bezpiecznie zatrzymaæ gry.", vbExclamation, Main.APP_NAME
End Sub
