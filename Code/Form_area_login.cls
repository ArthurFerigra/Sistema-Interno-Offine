VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_area_login"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Private Sub btn_mascara_Click()
If Me.txt_senha.InputMask = "" Then
    Me.txt_senha.InputMask = "Password"
Else
    Me.txt_senha.InputMask = ""
End If
End Sub
Private Sub Form_Open(Cancel As Integer)
DoCmd.OpenForm "area_login"
DoCmd.RunCommand acCmdAppMinimize
End Sub
Private Sub btn_Entrar_Click()


    usuario = Me.txt_login.Value
    senha = Me.txt_senha.Value

If usuario = "" Or senha = "" Then
    MsgBox "Preencha todos os campos!", vbExclamation, "Login"
    Exit Sub
End If


Set rs = CurrentDb.OpenRecordset( _
    "SELECT * FROM tb_admin " & _
    "WHERE (Login = '" & usuario & "' OR Email = '" & usuario & "') " & _
    "AND Senha = '" & senha & "';")

  
If rs.EOF Then
    MsgBox "Usuário ou senha incorretos!", vbCritical, "Erro"
    Me.txt_senha.Value = ""
    Me.txt_senha.SetFocus
Else

DoCmd.RunCommand acCmdAppRestore
DoCmd.Close acForm, Me.Name
DoCmd.RunCommand acCmdAppRestore
DoCmd.OpenForm "area_adm"
End If

    rs.Close
    Set rs = Nothing
End Sub

