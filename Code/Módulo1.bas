Attribute VB_Name = "Módulo1"
Public usuario As String
Public senha As String
Public db As Database 'Variável do Banco de dados
Public rs As Recordset 'Variável das Tabelas
Public sql, resp, linhas, novaLista, ultima, CPF, login, email, confirmar As String 'Variável do CRUD
Public total_item, preco_unitario, valorItem As Double
Public pos As Long
Public i As Integer
Function conectar_banco()
Set db = CurrentDb 'linka as tabelas do banco de dados
MsgBox ("Conectado"), vbInformation + vbOKOnly, "AVISO"
End Function
Function validar_leitura()
    If db Is Nothing Then
        conectar_banco
    End If
    Set rs = db.OpenRecordset(sql, dbOpenDynaset)
End Function

Function limpar_cep()
With Form_cadastro_clientes
        .txt_cep = ""
        .txt_endereco = ""
        .txt_bairro = ""
        .txt_cidade = ""
        .txt_uf = ""
        .txt_comp = ""
End With
End Function

Function limpar_cadastro()
With Form_cadastro_clientes
        .txt_cpf = ""
        .txt_nome = ""
        .txt_data_nasc = ""
        .txt_cep = ""
        .txt_endereco = ""
        .txt_bairro = ""
        .txt_cidade = ""
        .txt_uf = ""
        .txt_comp = ""
        .txt_email = ""
        .txt_fone = ""
        .btn_excluir.Enabled = False
        .txt_cpf.SetFocus
End With
End Function
