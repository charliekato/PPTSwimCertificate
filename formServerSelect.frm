VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} formServerSelect 
   Caption         =   "サーバー選択"
   ClientHeight    =   2359
   ClientLeft      =   100
   ClientTop       =   410
   ClientWidth     =   3140
   OleObjectBlob   =   "formServerSelect.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "formServerSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub UserForm_Initialize()

    txtBoxServerName.IMEMode = fmIMEModeAlpha

End Sub

'
' formServerSelect
'


Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        Call btnOK_Click
    End If
End Sub

Private Sub txtBoxServerName_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        Call btnOK_Click
    End If
End Sub


Private Sub btnOK_Click()
    Dim serverName As String
    serverName = txtBoxServerName.Text

    Dim myRecordset As New ADODB.Recordset
    Dim myQuery As String
    Unload Me
'    On Error GoTo MyError
    Set HyouShow.MyCon = New ADODB.Connection
    If serverName <> "localhost" Then
        HyouShow.MyCon.connectionString = _
            "Provider=SQLOLEDB;" & _
            "Data Source=" & serverName & "\SQLEXPRESS;" & _
            "Initial Catalog=Sw;" & _
            "User ID=Sw;" & _
            "Password=;"
    Else
        HyouShow.MyCon.connectionString = _
            "Provider=SQLOLEDB;" & _
            "Data Source=localhost\SQLEXPRESS;" & _
            "Initial Catalog=Sw;" & _
            "Integrated Security=SSPI;"
    End If
    HyouShow.MyCon.Open
    Dim eventPick As formEventNoPick
    Set eventPick = New formEventNoPick
    
    myQuery = "SELECT 大会番号, 大会名1 FROM 大会設定"
    myRecordset.Open myQuery, HyouShow.MyCon, adOpenStatic, adLockOptimistic, adLockReadOnly
    Do Until myRecordset.EOF
        formEventNoPick.listEvent.AddItem Right("   " & myRecordset!大会番号, 3) & "   " & if_not_null_string(myRecordset!大会名1)
        myRecordset.MoveNext
    Loop
    myRecordset.Close
    Set myRecordset = Nothing
    formEventNoPick.show vbModeless
    Exit Sub
MyError:
    MsgBox ("cannot access server " & serverName)
End Sub


