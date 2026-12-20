Attribute VB_Name = "Main"
Option Explicit

Private Enum Choice
    FirstChoice = 1
End Enum

Private Function Value() As Long
    Value = FirstChoice
End Function

Public Sub Example()
    Dim localValue As Long
    localValue = Value
    Debug.Print localValue, vbCrLf, xlUp
End Sub
