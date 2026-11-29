Attribute VB_Name = "Timer"
Option Explicit

Public Declare PtrSafe Function SetTimer Lib "user32" ( _
    ByVal hwnd As LongPtr, _
    ByVal nIDEvent As LongPtr, _
    ByVal uElapse As Long, _
    ByVal lpTimerFunc As LongPtr) As LongPtr

Public Declare PtrSafe Function KillTimer Lib "user32" ( _
    ByVal hwnd As LongPtr, _
    ByVal nIDEvent As LongPtr) As Long

Public Declare PtrSafe Function GetSystemMetrics Lib "user32" ( _
    ByVal nIndex As Long) As Long

Public TimerID As LongPtr

Sub startTimer()
    If Not gameStarted Then Exit Sub

    stopTimer
    If TimerID = 0 Then
        TimerID = SetTimer(0, 0, speed, AddressOf timerEvent)
    End If
    If TimerID = 0 Then Main.stopGame
End Sub

Sub timerEvent(ByVal hwnd As LongPtr, ByVal message As Long, _
               ByVal eventId As LongPtr, ByVal tickCount As Long)
    If Not gameStarted Or eventId <> TimerID Then Exit Sub

    On Error Resume Next
    If Not (Application.ActiveWorkbook Is ThisWorkbook) Then Exit Sub

    Main.mainLoop
End Sub

Sub stopTimer()
    If TimerID = 0 Then Exit Sub
    If KillTimer(0, TimerID) <> 0 Then TimerID = 0
End Sub
