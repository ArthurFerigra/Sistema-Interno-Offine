VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_cadastro_adm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub btn_criar_Click()
CPF = Me.txt_cpf.Value
login = Me.txt_login.Value
email = Me.txt_email.Value
senha = Me.txt_senha.Value
confirmar = Me.txt_confirmar_senha

    ' Verificação rápida de campos vazios
If CPF = "" Or login = "" Or email = "" Or senha = "" Or confirmar = "" Then
    MsgBox "Preencha todos os campos!", vbExclamation, "Aviso"
    Exit Sub
End If
    
If senha <> confirmar Then
    MsgBox "As senhas não coincidem!", vbCritical, "Erro"
    Me.txt_senha = ""
    Me.txt_confirmar_senha = ""
    Me.txt_senha.SetFocus
    Exit Sub
End If

    ' Montar o SQL de INSERT
    sql = "INSERT INTO tb_admin (CPF, Login, Email, Senha) " & _
          "VALUES ('" & CPF & "', '" & login & "', '" & email & "', '" & senha & "')"

    ' Executar o INSERT
    DoCmd.SetWarnings False
    DoCmd.RunSQL sql
    DoCmd.SetWarnings True

    MsgBox "Administrador criado com sucesso!", vbInformation, "Sucesso"

    ' Limpar os campos
    Me.txt_cpf = ""
    Me.txt_login = ""
    Me.txt_email = ""
    Me.txt_senha = ""
    Me.txt_confirmar_senha = ""
    
    Me.txt_cpf.SetFocus

End Sub
Private Sub btn_excluir_Click()


CPF = Me.txt_cpf.Value
    
If CPF = "" Then
    MsgBox "Digite o CPF do administrador que deseja excluir!", vbExclamation, "Aviso"
    Exit Sub
End If

    ' Confirmação
If MsgBox("Tem certeza que deseja excluir este administrador?", vbYesNo + vbQuestion, "Confirmar") = vbNo Then
    Exit Sub
End If


sql = "DELETE FROM tb_admin WHERE CPF = '" & CPF & "'"

DoCmd.SetWarnings False
DoCmd.RunSQL sql
DoCmd.SetWarnings True

MsgBox "Administrador excluído com sucesso!", vbInformation, "Sucesso"

    ' limpar os campos
    Me.txt_cpf = ""
    Me.txt_login = ""
    Me.txt_email = ""
    Me.txt_senha = ""
    Me.txt_confirmar_senha = ""

    Me.txt_cpf.SetFocus

End Sub

Private Sub Imagem15_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "area_adm"
End Sub

Private Sub txt_cpf_AfterUpdate()

CPF = Me.txt_cpf.Value

    ' limpa os campos antes de carregar
Me.txt_login = ""
Me.txt_email = ""
Me.txt_senha = ""
Me.txt_confirmar_senha = ""

    ' Se estiver vazio, não faz nada
If CPF = "" Then Exit Sub

    ' Busca no banco
Set rs = CurrentDb.OpenRecordset("SELECT * FROM tb_admin WHERE CPF = '" & CPF & "'")

    ' Se encontrou (EOF = False)
If Not rs.EOF Then
    Me.txt_login = rs!login
    Me.txt_email = rs!email
    Me.txt_senha = rs!senha
    Me.txt_confirmar_senha = rs!senha
    
Else
    MsgBox "Nenhum administrador encontrado com esse CPF.", vbExclamation, "Aviso"
End If

rs.Close
Set rs = Nothing

End Sub

