VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CLG_Evt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
'  Nhan su kien cua cac nut, hop chon, o chu tao dong tren hop Tuy chinh
'  va chuyen ve ham OnEvt cua hop thoai (Host)
' ===========================================================================
Option Explicit

Public WithEvents Btn As MSForms.CommandButton
Attribute Btn.VB_VarHelpID = -1
Public WithEvents Cbo As MSForms.ComboBox
Attribute Cbo.VB_VarHelpID = -1
Public WithEvents Txt As MSForms.TextBox
Attribute Txt.VB_VarHelpID = -1
Public Key As String
Public Host As Object

Private Sub Btn_Click()
    Host.OnEvt Key
End Sub

Private Sub Cbo_Change()
    Host.OnEvt Key
End Sub

Private Sub Txt_Change()
    Host.OnEvt Key
End Sub
