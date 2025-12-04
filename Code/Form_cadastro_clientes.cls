VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_cadastro_clientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Private Sub btn_excluir_Click()
resp = MsgBox("Deseja realmente excluir?", vbQuestion + vbYesNo, "AVISO")
    If resp = vbYes Then
        sql = "delete * from tb_clientes where cpf='" & txt_cpf & "'"
        db.Execute (sql)
        MsgBox ("Registro excluído com sucesso!"), vbInformation + vbOKOnly, "AVISO"
        limpar_cadastro
    End If
End Sub
Private Sub btn_gravar_Click()
If IsNull(txt_cpf) Or _
       IsNull(txt_nome) Or _
       IsNull(txt_data_nasc) Or _
       IsNull(txt_cep) Or _
       IsNull(txt_endereco) Or _
       IsNull(txt_comp) Or _
       IsNull(txt_fone) Or _
       IsNull(txt_email) Then

MsgBox "Preencha todos os campos!", vbExclamation + vbOKOnly, "ATENÇÃO"
Exit Sub
Else
sql = "SELECT * FROM tb_clientes WHERE cpf='" & txt_cpf & "'"
validar_leitura
If rs.EOF = False Then
        sql = "UPDATE tb_clientes SET " & _
        "nome='" & txt_nome & "', " & _
        "data_nascimento='" & txt_data_nasc & "', " & _
        "cep='" & txt_cep & "', " & _
        "endereco='" & txt_endereco & "', " & _
        "complemento='" & txt_comp & "', " & _
        "bairro='" & txt_bairro & "', " & _
        "cidade='" & txt_cidade & "', " & _
        "uf='" & txt_uf & "', " & _
        "fone='" & txt_fone & "', " & _
        "email='" & txt_email & "' " & _
        "WHERE cpf='" & txt_cpf & "'"

db.Execute (UCase(sql))
MsgBox "Dados alterados com sucesso!", vbInformation + vbOKOnly, "ATENÇÃO"

Else
    sql = "INSERT INTO tb_clientes (" & _
    "cpf, nome, data_nascimento, cep, endereco, complemento, bairro, cidade, uf, fone, email" & _
    ") VALUES (" & _
    "'" & txt_cpf & "', " & _
    "'" & txt_nome & "', " & _
    "'" & txt_data_nasc & "', " & _
    "'" & txt_cep & "', " & _
    "'" & txt_endereco & "', " & _
    "'" & txt_comp & "', " & _
    "'" & txt_bairro & "', " & _
    "'" & txt_cidade & "', " & _
    "'" & txt_uf & "', " & _
    "'" & txt_fone & "', " & _
    "'" & txt_email & "'" & _
    ")"

db.Execute (UCase(sql))
MsgBox "Dados cadastrados com sucesso!", vbInformation + vbOKOnly, "AVISO"
limpar_cadastro
End If
End If
End Sub
Private Sub Form_Load()
conectar_banco
btn_excluir.Enabled = True
txt_endereco.Enabled = False
txt_bairro.Enabled = False
txt_cidade.Enabled = False
txt_uf.Enabled = False
End Sub
Private Sub Imagem45_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "area_adm"
End Sub


Private Sub txt_cep_LostFocus()

sql = "SELECT * FROM tb_cep WHERE cep='" & Me.txt_cep & "'"
validar_leitura

If rs.EOF = False Then

    Me.txt_endereco = rs.Fields(1).Value
    Me.txt_cidade = rs.Fields(2).Value
    Me.txt_bairro = rs.Fields(3).Value
    Me.txt_uf = rs.Fields(4).Value


    Me.txt_endereco.Enabled = False
    Me.txt_cidade.Enabled = False
    Me.txt_bairro.Enabled = False
    Me.txt_uf.Enabled = False

    Me.txt_comp.SetFocus

Else
    resp = MsgBox("CEP não localizado!" & vbNewLine & _
                    "Deseja cadastrar o mesmo?", _
                    vbQuestion + vbYesNo, "AVISO")

If resp = vbYes Then

        Me.txt_endereco.Enabled = True
        Me.txt_bairro.Enabled = True
        Me.txt_cidade.Enabled = True
        Me.txt_uf.Enabled = True

        Me.txt_endereco.SetFocus
    End If
End If
End Sub
Private Sub txt_cep_DblClick(Cancel As Integer)
limpar_cep
End Sub

Private Sub txt_cpf_AfterUpdate()
sql = "SELECT * FROM tb_clientes WHERE cpf='" & Me.txt_cpf & "'"
validar_leitura
If rs.EOF = False Then
    Me.txt_nome = rs.Fields("nome").Value
    Me.txt_endereco = rs.Fields("endereco").Value
    Me.txt_cidade = rs.Fields("cidade").Value
    Me.txt_bairro = rs.Fields("bairro").Value
    Me.txt_uf = rs.Fields("uf").Value
    Me.txt_fone = rs.Fields("fone").Value
    Me.txt_cep = rs.Fields("cep").Value
    Me.txt_email = rs.Fields("email").Value
    Me.txt_data_nasc = rs.Fields("data_nascimento").Value
    Me.txt_comp = rs.Fields("complemento").Value

Else
        Me.txt_nome.SetFocus
    End If
End Sub
