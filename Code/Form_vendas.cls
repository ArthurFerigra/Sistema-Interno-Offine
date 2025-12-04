VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Vendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Private Sub cmb__categoria_AfterUpdate()
    Me.cmb_produto.RowSource = "SELECT nome FROM tb_produtos WHERE categoria='" & Me.cmb_categoria & "'"
End Sub
Private Sub btn_ad_carrinho_Click()
If Nz(cmb_produto, "") = "" Or Nz(txt_qntde, "") = "" Then
    MsgBox "Preencha produto e quantidade!", vbExclamation
    Exit Sub
End If
sql = "SELECT Preço_unitario, Quantidade FROM tb_produtos WHERE nome_produto='" & cmb_produto & "'"
Set rs = CurrentDb.OpenRecordset(sql)
If rs.EOF Then
    MsgBox "Produto não encontrado!", vbExclamation
    rs.Close
    Set rs = Nothing
    Exit Sub
End If
preco_unit = CDbl(rs!Preço_unitario)
If CDbl(txt_qntde) > CDbl(rs!Quantidade) Then
    MsgBox "Quantidade maior que o estoque!", vbExclamation
    rs.Close
    Set rs = Nothing
    Exit Sub
End If
total_item = CDbl(txt_qntde) * preco_unit
txt_carrinho = txt_carrinho & _
               txt_qntde & "x " & cmb_produto & "   " & _
               txt_qntde & "xR$" & preco_unit & " = R$" & total_item & vbCrLf
txt_valor_total = CDbl(Nz(txt_valor_total, 0)) + total_item
rs.Close
Set rs = Nothing
End Sub
Private Sub btn_excluir_compra_Click()
If Trim(txt_carrinho) = "" Then Exit Sub
linhas = Split(txt_carrinho, vbCrLf)
    For i = UBound(linhas) To 0 Step -1
        If Trim(linhas(i)) <> "" Then
            ultima = linhas(i)
            Exit For
        End If
    Next i
valorItem = CDbl(Replace(Split(ultima, "=")(1), "R$", ""))
txt_valor_total = CDbl(txt_valor_total) - valorItem
txt_carrinho = Left(txt_carrinho, Len(txt_carrinho) - Len(ultima) - 2) ' -2 por causa do vbCrLf
End Sub
Private Sub btn_finalizar_compra_Click()
If Trim(txt_carrinho) = "" Then
    MsgBox "Carrinho vazio!", vbExclamation
    Exit Sub
End If
If Nz(txt_valor_total, 0) = 0 Then
    MsgBox "Valor total inválido!", vbExclamation
    Exit Sub
End If
If Nz(cmb_formas_pag, "") = "" Then
    MsgBox "Escolha a forma de pagamento!", vbExclamation
    Exit Sub
End If
CurrentDb.Execute _
    "INSERT INTO tb_vendas (CPF, Data_venda, [Forma de Pagamento], Valor_total) " & _
    "VALUES ('" & txt_cpf & "', #" & Format(txt_data, "mm/dd/yyyy") & "#, '" & cmb_formas_pag & "', " & CDbl(txt_valor_total) & ")"
Set rs = CurrentDb.OpenRecordset("SELECT @@IDENTITY AS ID_venda")
idVenda = rs!ID_venda
rs.Close
linhas = Split(txt_carrinho, vbCrLf)
For i = 0 To UBound(linhas)
    linha = Trim(linhas(i))
    If linha <> "" Then
        Dim partes As Variant
        Dim temp As String

        partes = Split(linha, "x")
        qnt = CLng(Trim(partes(0)))

        temp = Split(linha, "   ")(0)
        nomeProd = Trim(Split(temp, "x")(1))

        totalItem = CDbl(Replace(Split(linha, "=")(1), "R$", ""))

        precoUnit = totalItem / qnt
        sql = "SELECT ID_produto FROM tb_produtos WHERE Nome_produto='" & nomeProd & "'"
        Set rs = CurrentDb.OpenRecordset(sql)
If Not rs.EOF Then
    idProduto = rs!ID_produto
Else
    MsgBox "Erro: Produto '" & nomeProd & "' não encontrado!", vbCritical
    rs.Close
    Exit Sub
End If
rs.Close
CurrentDb.Execute "INSERT INTO tb_itens_vendas (ID_venda, ID_produto, Qtnde) VALUES (" & _
            idVenda & ", " & idProduto & ", " & qnt & ")"
CurrentDb.Execute _
            "UPDATE tb_produtos SET Quantidade = Quantidade - " & qnt & _
            " WHERE ID_produto=" & idProduto
    End If
Next i
MsgBox "Venda finalizada com sucesso!", vbInformation
txt_carrinho = ""
txt_valor_total = ""
txt_qntde = ""
txt_qnt_est = ""
cmb_produto = Null
End Sub

Private Sub CabeçalhoDoFormulário_Click()

End Sub

Private Sub cmb_categoria_AfterUpdate()
    cmb_produto = Null
    cmb_produto.RowSource = "SELECT Nome_produto FROM tb_produtos WHERE Categoria='" & cmb_categoria & "' ORDER BY Nome_produto"
    cmb_produto.Requery

    txt_qnt_est = ""
    txt_valor_unit = ""
    txt_qntde = ""
End Sub
Private Sub cmb_produto_AfterUpdate()
If Nz(Me.cmb_produto, "") = "" Then
    Me.txt_qnt_est = ""
    Me.txt_qntde = ""
Exit Sub
End If
sql = "SELECT Quantidade, Preço_unitario FROM tb_produtos WHERE Nome_produto='" & Me.cmb_produto & "'"
Set rs = CurrentDb.OpenRecordset(sql)

If Not rs.EOF Then
    Me.txt_qnt_est = rs!Quantidade
End If
    rs.Close
    Set rs = Nothing

    Me.txt_qntde = ""
End Sub

Private Sub Imagem52_Click()
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "area_adm"
End Sub

Private Sub txt_cpf_AfterUpdate()
If IsNull(txt_cpf) Or txt_cpf = "" Then
    txt_cliente = ""
    Me.AllowEdits = False
    Me.AllowAdditions = False
    Me.AllowDeletions = False
    Exit Sub
End If
sql = "SELECT * FROM tb_clientes WHERE cpf='" & txt_cpf & "'"
Set rs = CurrentDb.OpenRecordset(sql)
If Not rs.EOF Then
    txt_cliente = rs!nome
    Me.txt_data = Date
    Me.AllowEdits = True
    Me.AllowAdditions = True
    Me.AllowDeletions = True
Else
    MsgBox "Cliente não encontrado! O formulário será bloqueado.", vbExclamation, "Aviso"
    txt_cliente = ""
    Me.AllowEdits = False
    Me.AllowAdditions = False
    Me.AllowDeletions = False
End If
rs.Close
Set rs = Nothing
End Sub

