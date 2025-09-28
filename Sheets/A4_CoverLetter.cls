VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "A4_Resume2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub SpinButton1_Change()
    ' Only allow zoom change if startup zoom setting is completed
    If Not disableZoomChange Then
        ActiveWindow.Zoom = SpinButton1.Value
    End If
End Sub

Private Sub ToggleMenuButton_Click()
    ToggleMenu
End Sub

