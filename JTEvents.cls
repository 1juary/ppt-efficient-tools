VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "JTEvents"
Option Explicit
Public WithEvents Host As PowerPoint.Application

Private Sub Host_WindowSelectionChange(ByVal Sel As Selection)
    JTTrack Sel
End Sub

Private Sub Host_WindowDeactivate(ByVal Pres As Presentation, ByVal Wn As DocumentWindow)
    JTReset
End Sub

Private Sub Host_PresentationClose(ByVal Pres As Presentation)
    JTClose Pres
End Sub
