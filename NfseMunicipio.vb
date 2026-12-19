Imports System.Text.RegularExpressions
Imports nfseabrasf.NFeXsd

Public NotInheritable Class NfseMunicipio
    Public Const SaoPaulo As String = "3550308"

    Private Class CadastroServico
        Public Property Nacional As String
        Public Property Municipal As String
        Public Property NBS As String
    End Class

    Public Shared Function LerServico(db As SGEDadosDataContext, produto As String, cidade As Integer) As TCCServ
        Const sql As String =
            "SELECT c.NFSeCodTribNac AS Nacional, m.NFSeCodTribMun AS Municipal, p.NBS " &
            "FROM Produtos p LEFT JOIN ProdutoCNAE c ON c.Produto = p.Codigo " &
            "LEFT JOIN CodTribMun m ON m.Produto = p.Codigo AND m.Cidade = {1} " &
            "WHERE p.Codigo = {0} AND p.Natureza = 8"
        Dim cadastro As CadastroServico = Nothing
        For Each linha In db.ExecuteQuery(Of CadastroServico)(sql, produto, cidade)
            If cadastro IsNot Nothing Then Throw New InvalidOperationException("Cadastro duplicado de serviço para o produto " & produto & " e cidade " & cidade)
            cadastro = linha
        Next
        If cadastro Is Nothing Then Return Nothing
        Return CriarServico(cadastro.Nacional, cadastro.Municipal, cadastro.NBS, produto)
    End Function

    Public Shared Function CriarServico(nacional As String, municipal As String, nbs As String, produto As String) As TCCServ
        nacional = If(nacional, "").Trim()
        municipal = If(municipal, "").Trim()
        nbs = If(nbs, "").Trim().Replace(".", "")
        If Not Regex.IsMatch(nacional, "^[0-9]{6}$") Then
            Throw New InvalidOperationException("Produto " & produto & ": informe o cTribNac com 6 dígitos no cadastro do serviço.")
        End If
        Dim servico As New TCCServ With {.cTribNac = nacional}
        If municipal <> "" Then
            If Not Regex.IsMatch(municipal, "^[0-9]{3}$") Then
                Throw New InvalidOperationException("Produto " & produto & ": o cTribMun deve conter 3 dígitos.")
            End If
            servico.cTribMun = municipal
        End If
        If nbs <> "" Then
            If Not Regex.IsMatch(nbs, "^[0-9]{9}$") Then
                Throw New InvalidOperationException("Produto " & produto & ": o NBS deve conter 9 dígitos.")
            End If
            servico.cNBS = nbs
        End If
        Return servico
    End Function
End Class
